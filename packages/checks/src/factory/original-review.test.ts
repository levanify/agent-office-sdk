import { expect, it } from 'vitest'
import { standingOf } from '../../factory/release/standing.ts'

it('M04 withholds original claims when unrelated passing cases share a prefix', () => {
  const flagged = [
    'A04',
    'A11',
    'C02',
    'C03',
    'G01',
    'N15',
    'P07',
    'P10',
    'R03',
    'R08',
    'S05',
    'T06',
    'T09',
    'T10',
    'T11',
    'T12',
    'T13',
    'U02',
    'V02',
  ]
  for (const id of flagged) {
    const result = standingOf(
      { id, does: 'Reviewed requirement', judge: 'Rule', unit: '1.3' },
      {
        named: new Set([id]),
        ran: [{ file: 'undo.test.ts', title: id + ' undoes an edit', state: 'passed' }],
        units: [],
        ownerSaid: [],
        officeSaid: [],
      },
    )
    expect(result.state, id).toBe('open')
    expect(result.why).toContain('Coverage review')
  }
})

it('M04 requires each reviewed case exactly once in its own file with a passing result', async () => {
  const { missingExamples } = await import('../../factory/release/original-review.ts')
  const first = { file: 'contracts.test.ts', title: 'C03 refuses unknown fields' }
  const second = { file: 'contracts.test.ts', title: 'C03 refuses misspelled dependencies' }
  const passed = { ...first, state: 'passed' } satisfies import('../../factory/release/standing.ts').Ran
  const cases = [first, second]
  expect(missingExamples(cases, [passed, { ...second, state: 'passed' }])).toEqual([])
  expect(missingExamples(cases, [passed, { ...second, state: 'failed' }])).toEqual([second.title])
  expect(missingExamples(cases, [passed, { ...second, state: 'did not run' }])).toEqual([second.title])
  expect(missingExamples(cases, [passed, passed])).toEqual([first.title, second.title])
  expect(missingExamples(cases, [passed, { ...second, file: 'other.test.ts', state: 'passed' }])).toEqual([
    second.title,
  ])
})

it('M04 credits reviewed contract cases only from the verified suite', () => {
  for (const [file = '', title = ''] of [
    [
      'packages/checks/src/server/nested-folders.test.ts',
      'G01 preserves nested folder identities through moves, name collisions, limits and undo [cap:ACTION-EDIT]',
    ],
    [
      'packages/checks/src/server/agent-authority.test.ts',
      'T06 enforces viewer, read-only and removed access across agent operations [cap:ACTION-EDIT]',
    ],
    [
      'packages/checks/src/contracts/action-evolution.test.ts',
      'C02 reads extended MCP search results and future refusal codes with older contracts [cap:ACTION-SEARCH]',
    ],
    [
      'packages/checks/src/contracts/action-evolution.test.ts',
      'C03 refuses misspelled dependencies and future fields before editing through each door [cap:ACTION-EDIT]',
    ],
  ]) {
    const id = title.slice(0, 3)
    const standing = (filename: string) =>
      standingOf(
        { id, does: 'Contract', judge: 'Rule', unit: '4.6' },
        {
          named: new Set([id]),
          ran: [{ file: filename, title, state: 'passed' }],
          units: [],
          officeSaid: [],
          ownerSaid: [],
        },
      ).state
    expect(standing('elsewhere.test.ts')).toBe('open')
    expect(standing(file)).toBe('proven')
  }
})

it('M04 requires T02 batch and T11 consent evidence before qualifying the corresponding agent workflows [cap:WORK-G1]', () => {
  for (const [name, title] of [
    ['named-inserts', 'T02 reuses both inserted rows and a new sheet in one agent batch [cap:ACTION-EDIT]'],
    ['connecting-apps', 'T11 restricts chat searches to current consent and its intended service [cap:ACTION-SEARCH]'],
  ] satisfies [string, string][]) {
    const id = title.slice(0, 3)
    const file = 'packages/checks/src/server/' + name + '.test.ts'
    const test = { file, title, state: 'passed' } satisfies import('../../factory/release/standing.ts').Ran
    const check = (...ran: import('../../factory/release/standing.ts').Ran[]) =>
      standingOf(
        { id, does: 'Agent workflow', judge: 'Rule', unit: '5.4' },
        { named: new Set([id]), ran, units: [], ownerSaid: [], officeSaid: [] },
      ).state
    expect(check({ ...test, title: id + ' parses a request' }), id).toBe('open')
    expect(check({ ...test, file: 'different.test.ts' })).toBe('open')
    expect(check(test, test)).toBe('open')
    expect(check({ ...test, state: 'failed' })).toBe('open')
    expect(check(test)).toBe('proven')
  }
})

it('M04 withholds unsupported batch, file, calculation and search claims [cap:WORK-G1]', async () => {
  const { coverageGap } = await import('../../factory/release/original-review.ts')
  for (const id of ['A08', 'F06', 'N02', 'N20', 'T02', 'T08']) {
    const gap = coverageGap(id, [{ file: 'other.test.ts', title: id + ' reads a file', state: 'passed' }])
    expect(gap ?? '').toContain('Coverage review required for ' + id)
  }
})
