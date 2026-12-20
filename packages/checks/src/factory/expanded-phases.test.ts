import { expect, it } from 'vitest'
import { assess, type Claim, type Inventory } from '../../factory/expanded/assess.ts'

const file = 'packages/sheet/src/calculator/inputs.test.ts', title = 'N05 reads a clock [cap:FN-TIMEVALUE]', digest = 'b'.repeat(64)
const id = 'FN-TIMEVALUE', parent = 'SH-42', path = 'packages/sheet/src/formulas/timevalue.ts'
const claim: Claim = { id, stage: 'partial', sources: [{ path, digest }], tests: [{ file, title, digest, covers: ['behavior', 'sdk'] }], receipts: [] }
const fixture: Inventory = {
  claims: [claim], specs: [{ id, parents: [parent], required: ['behavior', 'sdk', 'http', 'mcp', 'native'] }, { id: parent, parents: [], required: ['behavior'] }],
  files: new Map([[file, digest], [path, digest]]), titles: [{ file, title }], changed: [], ran: [{ file, title, state: 'passed' }],
}

it('M04 separates passing cases from complete coverage, native proof and release status', () => {
  const audit = assess(fixture)
  expect(audit).toHaveProperty('phases')
  expect(audit.phases.get(id)).toMatchObject({
    specification: 'registered', implementation: 'partial', automated: 'partial', cases: 'passed',
    uncovered: ['http', 'mcp', 'native'], firstFailure: 'missing', integration: 'missing', native: 'missing', performance: 'missing', release: 'hold',
  })
  expect(audit.phases.get(parent)).toMatchObject({ implementation: 'unassessed', automated: 'unassessed', native: 'not applicable', childrenOnHold: [id] })
})

it('M04 distinguishes an unrun case from a failed or skipped one in the progress ledger', () => {
  const unrun = assess({ ...fixture, ran: undefined })
  expect(unrun).toHaveProperty('phases')
  expect(unrun.phases.get(id)).toMatchObject({ cases: 'not run', automated: 'not run' })
  for (const state of ['failed', 'did not run'] as const) {
    const audit = assess({ ...fixture, ran: [{ file, title, state }] })
    expect(audit.phases.get(id)).toMatchObject({ cases: 'failed', automated: 'failed', release: 'hold' })
  }
})
