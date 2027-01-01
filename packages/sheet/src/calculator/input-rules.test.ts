import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { InputRule } from '../model/sheet-parts.ts'
import { readFormula, storeFormula } from './formula-text.ts'
import { InputRules, judgeTyped, rulesBroken, type Offered } from './input-rules.ts'
import { worked, type WorkedWorkbook } from './worked-workbook.ts'
import { writeCell, type WrittenCell } from './written-workbook.ts'

interface Rule {
  readonly on: string
  readonly first?: string
  readonly second?: string
  readonly [more: string]: unknown
}
const boxOf = (made: WorkedWorkbook, address: string) => {
  const found = made.book.find(`S!${address}`)
  if (found === undefined) throw new Error(address)
  return found
}
function ruled(
  cells: { readonly [address: string]: WrittenCell },
  { on, first, second, ...more }: Rule,
  names: { readonly [name: string]: string } = {},
): WorkedWorkbook {
  const made = worked(cells, { names }),
    { sheet, area, box } = boxOf(made, on)
  const formula = (text: string): unknown => {
    const read = readFormula(text, { book: made.book, sheet, row: box.fromRow, column: box.fromColumn })
    if (isRefusal(read)) throw new Error(read.message)
    return storeFormula(read)
  }
  made.book.putPart(sheet.id, 'inputRules', [
    Schema.decodeUnknownSync(InputRule)({
      id: 'e_1',
      areas: [area],
      kind: 'custom',
      compare: 'between',
      blankAllowed: true,
      dropdown: true,
      strict: 'stop',
      ...(first === undefined ? {} : { first: formula(first) }),
      ...(second === undefined ? {} : { second: formula(second) }),
      ...more,
    }),
  ])
  return made
}
function typed(
  made: WorkedWorkbook,
  address: string,
  ...offered: readonly (Offered | number | string | boolean | null)[]
): readonly string[] {
  const { sheet, box } = boxOf(made, address)
  return offered.map(
    (one) =>
      judgeTyped(
        made.book,
        sheet,
        { row: box.fromRow, column: box.fromColumn },
        typeof one === 'object' && one !== null ? one : { value: one },
      )?.kind ?? 'fits',
  )
}
it('S25 a formula of your own decides, and reads the value that is being typed', () => {
  const made = ruled({ A1: 5, B1: '=A1*2' }, { on: 'A1:A9', first: '=A1>0' })
  expect(typed(made, 'A1', -1, 0, 3, 'North', true)).toEqual(['stop', 'stop', 'fits', 'fits', 'fits'])
  expect(typed(made, 'A4', -1, 3)).toEqual(['stop', 'fits'])
  expect(made.values('A1', 'A4', 'B1')).toEqual([5, null, 10])
  expect(made.state('B1')).toBe('calculated')
})
it('S25 a rule may read what depends on the cell, and nothing stays of the trial', () => {
  const made = ruled({ A1: 10, A2: 20, A3: '=SUM(A1:A2)', C1: '=A3*2' }, { on: 'A1:A2', first: '=$A$3<=100' })
  expect(typed(made, 'A1', 80, 81)).toEqual(['fits', 'stop'])
  expect(made.values('A1', 'A3', 'C1')).toEqual([10, 30, 60])
  made.type({ A1: 11 })
  expect(made.values('A3', 'C1')).toEqual([31, 62])
})
it('S25 no value twice', () => {
  const made = ruled({ A1: 'North', A2: 'South' }, { on: 'A1:A9', first: '=COUNTIF($A$1:$A$9,A1)=1' })
  expect(typed(made, 'A3', 'north', 'East')).toEqual(['stop', 'fits'])
  expect(typed(made, 'A1', 'North', 'South')).toEqual(['fits', 'stop'])
})
it('S25 a formula that is typed is judged by its result', () => {
  const made = ruled({ B1: 7, B2: -7 }, { on: 'A1:A9', first: '=A1>0' })
  expect(typed(made, 'A2', { formula: '=B1' }, { formula: '=B2' }, { formula: '=B1+B2' })).toEqual([
    'fits',
    'stop',
    'stop',
  ])
  expect(
    typed(
      ruled({ B1: 7 }, { on: 'A1', kind: 'whole', first: '=1', second: '=5' }),
      'A1',
      { formula: '=B1' },
      { formula: '=B1-3' },
    ),
  ).toEqual(['stop', 'fits'])
})
it('S25 limits that are worked out, and that move with the row', () => {
  const made = ruled({ B1: 1, C1: 5, B2: 10, C2: 50 }, { on: 'A1:A9', kind: 'decimal', first: '=B1', second: '=C1*2' })
  expect(typed(made, 'A1', 0, 10, 11)).toEqual(['stop', 'fits', 'stop'])
  expect(typed(made, 'A2', 9, 100, 101)).toEqual(['stop', 'fits', 'stop'])
})
it('S25 an empty limit lets everything in, unless blanks are not ignored', () => {
  const limit = { on: 'A1', kind: 'decimal', compare: 'greaterThan', first: '=B1' }
  expect(typed(ruled({}, limit), 'A1', -5, 5)).toEqual(['fits', 'fits'])
  expect(typed(ruled({}, { ...limit, blankAllowed: false }), 'A1', -5, 5, null)).toEqual(['stop', 'fits', 'stop'])
})
it('S25 lists: typed in the rule, in cells, under a name, worked out, and longer than the menu', () => {
  const cells = { D1: 'North', D2: 'South', D3: 10, D4: 0.5 }
  expect(
    typed(ruled({}, { on: 'A1', kind: 'list', first: '="North, 5,10%"' }), 'A1', 'North', 'north', 5, 0.1, 6),
  ).toEqual(['fits', 'stop', 'fits', 'fits', 'stop'])
  for (const first of ['=$D$1:$D$4', '=Places', '=INDIRECT("D1:D4")', '=OFFSET($D$1,0,0,4,1)']) {
    const made = ruled(cells, { on: 'A1', kind: 'list', first }, { Places: '=S!$D$1:$D$4' }),
      { sheet } = boxOf(made, 'A1'),
      [rule] = sheet.parts.inputRules
    expect(typed(made, 'A1', 'North', 'south', 10, 0.5, 'East', 'Nor*', 11)).toEqual([
      'fits',
      'fits',
      'fits',
      'fits',
      'stop',
      'stop',
      'stop',
    ])
    expect(rule === undefined ? [] : new InputRules(made.book, sheet).choices(rule, { row: 1, column: 1 })).toEqual([
      'North',
      'South',
      '10',
      '0.5',
    ])
  }
  const long = ruled(Object.fromEntries(Array.from({ length: 1_500 }, (_, i) => [`D${i + 1}`, `Item ${i + 1}`])), {
    on: 'A1',
    kind: 'list',
    first: '=$D$1:$D$1500',
  })
  expect(typed(long, 'A1', 'Item 1400', 'Item 1501')).toEqual(['fits', 'stop'])
})
it('S25 a list that depends on the cell beside it moves with the row', () => {
  const made = ruled(
    { B1: 'D1:D2', B2: 'D3:D4', D1: 'a', D2: 'b', D3: 'c', D4: 'd' },
    { on: 'A1:A2', kind: 'list', first: '=INDIRECT(B1)' },
  )
  expect([...typed(made, 'A1', 'b', 'c'), ...typed(made, 'A2', 'b', 'c')]).toEqual(['fits', 'stop', 'stop', 'fits'])
})
it('S25 warns, mentions, or keeps quiet, as the rule says', () => {
  const rule = { on: 'A1', first: '=A1>0' }
  expect(
    [{ strict: 'warning' }, { strict: 'information' }, { silent: true }].map(
      (more) => typed(ruled({}, { ...rule, ...more }), 'A1', -1)[0],
    ),
  ).toEqual(['warning', 'information', 'fits'])
})
it('S25 counts the new values that break the rules of their cells', () => {
  const made = ruled({ A1: 5, A2: -1, A3: 'x', A4: 0, A6: -2, B1: -9 }, { on: 'A1:A9', first: '=A1>0' }),
    { sheet, box } = boxOf(made, 'A1:B5')
  const found = rulesBroken(made.book, [{ sheet, box }])
  expect(found?.count).toBe(2)
  expect(found?.message).toContain('S!A2')
  expect(rulesBroken(made.book, [{ sheet, box: boxOf(made, 'B1:B9').box }])).toBeUndefined()
})
it('S25 says a limit for the row it is about', () => {
  const made = ruled({}, { on: 'A1:A9', first: '=A1>B1' }),
    { sheet } = boxOf(made, 'A1'),
    [rule] = sheet.parts.inputRules
  expect(rule === undefined ? '' : new InputRules(made.book, sheet).says(rule, { row: 3, column: 1 })).toContain(
    'A3>B3',
  )
})
it('S25 judges by what stands in the cells now, also while the results of the last edits are still on their way', () => {
  const made = ruled({ A1: 5, B1: 100 }, { on: 'A1:A9', first: '=A1<$B$1' }),
    { sheet, box } = boxOf(made, 'A1:A3')
  writeCell(made.book, 'S', 'B1', 10)
  writeCell(made.book, 'S', 'A2', 50)
  writeCell(made.book, 'S', 'A1', 6)
  expect(made.book.settled).toBe(false)
  expect(typed(made, 'A4', 9, 11)).toEqual(['fits', 'stop'])
  expect(rulesBroken(made.book, [{ sheet, box }])).toMatchObject({ count: 1 })
  expect(made.book.settled).toBe(false)
})
