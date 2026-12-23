import { it, expect } from 'vitest'
import { assess, type Claim, type Inventory } from '../../factory/expanded/assess.ts'

const levels = ['parent', 'middle', 'leaf']
const file = 'cases.test.ts'
const digest = 'b'.repeat(64)
const complete: Inventory = {
  specs: levels.map((id, index) => ({
    id,
    parents: levels.slice(Math.max(0, index - 1), index),
    required: ['behavior'],
  })),
  claims: levels.map((id): Claim => ({
    id,
    stage: 'implemented',
    sources: [{ path: 'engine.ts', digest }],
    tests: [{ file, title: id, digest, covers: ['behavior'] }],
    receipts: [
      { kind: 'red', report: { path: 'red.json', digest } },
      { kind: 'integration', report: { path: 'run.json', digest } },
      { kind: 'performance', report: { path: 'timing.json', digest } },
    ],
  })),
  files: new Map([
    [file, digest],
    ['engine.ts', digest],
  ]),
  changed: [],
  titles: levels.map((title) => ({ file, title })),
  ran: undefined,
}

it('M04 reports unfinished children until a complete run has passed at every level [cap:WORK-G1]', () => {
  const structural = assess(complete)
  expect(structural.ready).toBe(false)
  expect(structural.phases.get('parent')).toMatchObject({
    release: 'hold',
    childrenOnHold: ['middle'],
    cases: 'not run',
  })
  expect(structural.errors.toSorted()).toEqual(['middle has unfinished children', 'parent has unfinished children'])
  const ran: Inventory['ran'] = levels.map((title) => ({ file, title, state: 'passed' }))
  expect(assess({ ...complete, ran }).ready).toBe(true)
  for (const state of ['failed', 'did not run'] as const) {
    const result = assess({ ...complete, ran: ran.map((test) => (test.title === 'leaf' ? { ...test, state } : test)) })
    expect(result.ready).toBe(false)
    expect(result.errors).toContain('parent has unfinished children')
  }
  for (const claims of [
    complete.claims.slice(0, 2),
    complete.claims.map((claim): Claim => (claim.id === 'leaf' ? { ...claim, stage: 'partial' } : claim)),
    complete.claims.map((claim) =>
      claim.id === 'leaf' ? { ...claim, receipts: claim.receipts.filter((r) => r.kind !== 'performance') } : claim,
    ),
  ]) {
    const result = assess({ ...complete, claims })
    expect(result.ready).toBe(false)
    expect(result.errors).toContain('middle has unfinished children')
    expect(result.errors).toContain('parent has unfinished children')
  }
})
