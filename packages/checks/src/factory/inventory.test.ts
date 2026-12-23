import { expect, it } from 'vitest'
import type { Entry, Facts, Product, Proof } from '../../factory/inventory/entry.ts'
import { outcomeOf, pageOf } from '../../factory/inventory/page.ts'
import { problemsIn } from '../../factory/inventory/problems.ts'
import { factsOf } from '../../factory/inventory/facts.ts'
import { products } from '../../factory/inventory/products.ts'
import { ourRepository } from './small-repository.ts'

const file = 'packages/sheet/src/watch.test.ts',
  watch: Entry = { id: 'SH-46', name: 'Watch cells', edits: ['setCellWatch'] },
  all: readonly Proof[] = (['works', 'saved', 'undone', 'refused'] as const).map((basic) => ({ basic, file }))
const sheets = (entries: readonly Entry[], edits: readonly string[] = ['setCellWatch', 'rename']): Product => ({
  name: 'Sheets',
  entries,
  edits,
  functions: ['SUM'],
})
const facts = (more: Partial<Facts> = {}): Facts => ({
  names: new Map([['SH-46', 'Watch cells']]),
  tests: new Map([
    ['SH-46', [file]],
    ['FN-SUM', [file]],
  ]),
  proofs: new Map([['SH-46', all]]),
  marked: new Map([['SH-46', [file]]]),
  ...more,
})

it('M07 finds nothing wrong in our own inventory', () => {
  expect(problemsIn(products, factsOf(ourRepository))).toEqual([])
})
it('M07 refuses an edit without a feature, an edit that is gone, and one with two features', () => {
  const both: Entry = { ...watch, id: 'SH-47' },
    known = facts({
      names: new Map([
        ['SH-46', 'Watch cells'],
        ['SH-47', 'Watch cells'],
      ]),
      tests: new Map([
        ['SH-46', [file]],
        ['SH-47', [file]],
        ['FN-SUM', [file]],
      ]),
      proofs: new Map([
        ['SH-46', all],
        ['SH-47', all],
      ]),
    })
  expect(problemsIn([sheets([watch])], facts())).toEqual([])
  expect(problemsIn([sheets([watch], ['setCellWatch', 'addChart'])], facts())).toEqual([
    'Sheets: the edit addChart belongs to no feature',
  ])
  expect(problemsIn([sheets([watch], [])], facts())).toEqual(['Sheets: there is no edit setCellWatch any more'])
  expect(problemsIn([sheets([watch, both])], known)).toEqual(['Sheets: the edit setCellWatch belongs to two features'])
})
it('M07 refuses a feature or a function without a test, and a test for an unknown feature', () => {
  expect(problemsIn([sheets([watch])], facts({ tests: new Map([['SH-46', []]]) }))).toEqual([
    'Sheets: the function SUM has no test',
    'SH-46 Watch cells has no test',
  ])
  expect(problemsIn([sheets([watch])], facts({ marked: new Map([['SH-99', [file]]]) }))).toEqual([
    `${file} names SH-99, which does not exist`,
  ])
})
it('M07 asks for each basic proof, and for the end of an excuse that is no longer needed', () => {
  const withoutUndo = facts({ proofs: new Map([['SH-46', all.filter((p) => p.basic !== 'undone')]]) }),
    excused: Entry = { ...watch, without: { undone: 'open' } }
  expect(problemsIn([sheets([watch])], withoutUndo)).toEqual(['SH-46 Watch cells has no test that it is undone'])
  expect(problemsIn([sheets([excused])], withoutUndo)).toEqual([])
  expect(problemsIn([sheets([excused])], facts())).toEqual([
    'SH-46 Watch cells has a test that it is undone now. Take "undone" out of "without"',
  ])
  expect(problemsIn([sheets([{ ...watch, isTimed: true }])], facts())).toEqual([
    'SH-46 Watch cells lost its speed test',
  ])
})
it('M07 shows passed only when every test file of a feature passed', () => {
  const other = 'packages/sheet/src/other.test.ts'
  expect(outcomeOf([file, other], new Map([[file, 'passed']]))).toBe('not run')
  expect(
    outcomeOf(
      [file, other],
      new Map([
        [file, 'passed'],
        [other, 'failed'],
      ]),
    ),
  ).toBe('failed')
  expect(pageOf([sheets([watch])], facts(), new Map([[file, 'passed']]), 'abc')).toContain(
    '| SH-46 | Watch cells | setCellWatch | yes | yes | yes | yes |  | 1 | passed |',
  )
})
