import { expect, it } from 'vitest'
import { original } from '../../factory/expanded/catalog.ts'
import { ourRepository } from './small-repository.ts'

it('M04 includes the V1 split and original evidence links in the protected registry', async () => {
  const text = await original(ourRepository, 'v1-baseline.json')
  expect(text).toContain('6fc28da9847abec3a84111da06d1ffd12ecc8c0f')
})

import { v1Report } from '../../factory/expanded/v1.ts'

const scope = { original: ['N05', 'A01'], active: { 'SH-01': ['N05'], 'BO-01': ['A01'] }, deferred: ['SH-02'] }
const sheet = {
  id: 'SH-01',
  family: 'Benchmark',
  parents: [],
  release: 'hold',
  implementation: 'partial',
  tests: [{ title: 'N05 links a cell' }],
}
const board = { ...sheet, id: 'BO-01', family: 'Additional', tests: [{ title: 'A01 edits a frame' }] }
const later = { ...sheet, id: 'SH-02', implementation: 'unassessed', tests: [] }
const shared = { ...sheet, id: 'CMD-ONE', family: 'Command', parents: ['SH-01', 'BO-01'] }
const leaf = { ...shared, id: 'LEAF', parents: ['CMD-ONE'] }
const rows = [sheet, board, later, shared, leaf]

it('M04 counts shared descendants once and separates deferred release holds from active qualification', () => {
  const result = v1Report(scope, scope.original, rows)
  expect(result.errors).toEqual([])
  expect(result.active).toEqual(['SH-01', 'BO-01'])
  expect(result.dependencies).toEqual(['CMD-ONE', 'LEAF'])
  expect(result.blocked).toEqual(['SH-01', 'BO-01', 'CMD-ONE', 'LEAF'])
  expect(result.deferred).toEqual(['SH-02'])
  const ready = v1Report(
    scope,
    scope.original,
    rows.map((row) => (row === later ? row : { ...row, implementation: 'implemented', release: 'ready' })),
  )
  expect(ready.blocked).toEqual([])
  expect(ready.deferred).toEqual(['SH-02'])
})
it('M04 rejects drift, lost overlap and new claims on deferred roadmap IDs even when totals match', () => {
  for (const changed of [
    { ...sheet, id: 'SH-00' },
    { ...sheet, tests: [{ title: 'A01 unrelated' }] },
    { ...sheet, implementation: 'unassessed' },
    { ...later, implementation: 'partial' },
    { ...later, release: 'ready' },
  ]) {
    const items = rows.map((r) => (r === (changed.id === 'SH-02' ? later : sheet) ? changed : r))
    expect(v1Report(scope, scope.original, items).errors.length).toBeGreaterThan(0)
  }
  expect(v1Report(scope, ['A01', 'A01'], rows).errors.length).toBeGreaterThan(0)
  expect(v1Report(scope, scope.original, [...rows, later]).errors.length).toBeGreaterThan(0)
})
