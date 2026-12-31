import { Result } from 'effect'
import { readAs } from '@office/core'
import { describe, expect, it } from 'vitest'
import { evidence, bindingErrors, compareFiles } from '../../factory/expanded/proof.ts'

const old = new Map([
  ['old.ts', 'a'],
  ['gone.ts', 'b'],
  ['same.ts', 'c'],
])
const now = new Map([
  ['old.ts', 'b'],
  ['new.ts', 'a'],
  ['same.ts', 'c'],
])
const file = 'packages/sheet/src/calculator/investment.test.ts',
  title = 'N05 checks a formula',
  digest = 'f'.repeat(64)
const test = { file, title, digest, covers: ['behavior'] } as const
const claim = {
  id: 'FN-IRR',
  stage: 'partial',
  tests: [test],
  sources: [{ path: 'packages/sheet/src/formulas/finance/irr.ts', digest }],
  receipts: [],
} as const

describe('expanded evidence controls', () => {
  it('M04 catches untracked, modified and deleted files while ignoring unchanged inputs', () => {
    expect(compareFiles(old, now).sort()).toEqual(['gone.ts', 'new.ts', 'old.ts'])
  })
  it('M04 requires new work to prove its failure first and label the case, even for partial claims', () => {
    expect(bindingErrors(claim, [])).toEqual([])
    const problems = bindingErrors(claim, [claim.sources[0].path, file]).join(' ')
    expect(problems).toContain('red')
    expect(problems).toContain('cap:FN-IRR')
  })
  it('M04 refuses to substitute a test for product code or a single unit test for all transport runs', () => {
    expect(bindingErrors({ ...claim, sources: [{ path: file, digest }] }, []).join(' ')).toContain(file)
    expect(
      bindingErrors({ ...claim, tests: [{ ...test, covers: ['behavior', 'sdk', 'mcp', 'http'] }] }, []).join(' '),
    ).toContain('sdk')
  })
  it('M04 rejects a prose receipt, a path outside the repository and self-reported success', () => {
    expect(Result.isSuccess(readAs(evidence, 'all passed'))).toBe(false)
    expect(Result.isSuccess(readAs(evidence, { kind: 'native', path: '../results' }))).toBe(false)
    expect(Result.isSuccess(readAs(evidence, { kind: 'integration', passed: true }))).toBe(false)
  })
})

it('M04 fails closed on missing or interrupted test runs and reports skipped cases', async () => {
  const { readRun } = await import('../../factory/expanded/verify.ts')
  expect(() => readRun('/sdk/', '{}')).toThrow()
  expect(() => readRun('/sdk/', '{"success":false,"testResults":[]}')).toThrow()
  const output = {
    success: true,
    testResults: [{ name: '/sdk/' + file, assertionResults: [{ title, status: 'skipped' }] }],
  }
  expect(readRun('/sdk/', JSON.stringify(output))).toEqual([{ file, title, state: 'did not run' }])
})

it('M04 refuses a change with an unregistered or absent feature reference before the factory accepts it', async () => {
  const { changeErrors } = await import('../../factory/expanded/verify.ts')
  const known = new Set(['SH-42']),
    base = [{ file, title }]
  const named = (id: string) => [{ file, title: title + ' [cap:' + id + ']' }]
  expect(changeErrors(known, base, base)).toHaveLength(1)
  expect(changeErrors(known, base, named('SH-43')).join(' ')).toContain('SH-43')
  expect(changeErrors(known, base, named('SH-42'))).toEqual([])
})

it('M04 prevents loss of an independently linked behavioral case or an earlier coverage surface', async () => {
  const { lostCoverage } = await import('../../factory/expanded/proof.ts')
  const history = [{ id: claim.id, file, title, covers: ['behavior', 'boundary'] }]
  expect(lostCoverage(history, []).join(' ')).toContain(claim.id)
  expect(lostCoverage(history, [claim]).join(' ')).toContain('boundary')
  expect(lostCoverage([{ id: claim.id, file, title, covers: ['behavior'] }], [claim])).toEqual([])
})

it('M04 preserves existing case names in shared test files and requires an ID on the added case', () => {
  const history = [{ id: claim.id, file, title, covers: ['behavior'] }]
  expect(bindingErrors(claim, [file], history)).toEqual([])
  const fresh = { ...claim, tests: [{ ...test, title: 'N05 new case' }] }
  expect(bindingErrors(fresh, [file], history).join(' ')).toContain('cap:FN-IRR')
})

it('M04 binds a generated case only to its declared edit, host and original template', async () => {
  const { editCase } = await import('../../factory/expanded/commands.ts')
  const deck = { operation: 'deck.edit.rename', id: 'CMD-DECK-RENAME' }
  const example = 'E01 rename is done, undone to the same file, done again, saved, replayed and opened again (1)'
  const path = 'packages/checks/src/decks/every-edit.test.ts'
  expect(editCase(deck, path, example)).toBe(
    '${proves} ${edit} is done, undone to the same file, done again, saved, replayed and opened again (${i + 1})',
  )
  expect(editCase(deck, path, example.replace('rename', 'addSlide'))).toBeUndefined()
  expect(editCase(deck, 'packages/checks/src/documents/every-edit.test.ts', example)).toBeUndefined()
})
