import { expect, it } from 'vitest'
import { ownership } from '../../factory/expanded/owners.ts'

const owner = { id: 'SH-01', primary: 'sheets', contributors: ['platform', 'charts'] }
const registry = { original: [{ ...owner, id: 'S01' }], expanded: [owner] }

it('M04 requires a unique primary and distinct contributors for every entry in both inventories', () => {
  const check = (value: unknown) => ownership(JSON.stringify(value), ['S01'], ['SH-01'])
  expect(check(registry).expanded.get('SH-01')).toEqual(owner)
  for (const expanded of [[], [owner, owner], [owner, { ...owner, id: 'SH-02' }], [{ ...owner, primary: 'unknown' }], [{ ...owner, contributors: ['sheets'] }], [{ ...owner, contributors: ['main', 'main'] }]]) {
    expect(() => check({ ...registry, expanded })).toThrow()
  }
  expect(() => check({ ...registry, original: [owner] })).toThrow()
})
