import { expect, it } from 'vitest'
import { v1At, v1Report } from '../../factory/expanded/v1.ts'
import { ourRepository } from './small-repository.ts'

it('M04 activates all 406 features and keeps prior evidence and new dependencies mandatory [cap:WORK-G1]', async () => {
  const scope = await v1At(ourRepository)
  const active = Object.keys(scope.active)
  expect(active).toHaveLength(406)
  expect(scope.deferred).toEqual([])
  expect(scope.original).toHaveLength(241)
  expect(active.filter((id) => scope.active[id]?.length === 0)).toHaveLength(196)
  expect(scope.active['PD-70']).toEqual([])
  expect(scope.active['SH-01']?.length).toBeGreaterThan(0)
  const rows = Object.entries(scope.active).map(([id, links]) => ({
    id,
    family: 'Benchmark',
    parents: [],
    release: 'hold',
    implementation: links.length === 0 ? 'unassessed' : 'partial',
    tests: links.map((link) => ({ title: link + ' existing behavior' })),
  }))
  const leaf = {
    id: 'SHARED',
    family: 'Command',
    parents: ['PD-70', 'SH-01'],
    release: 'hold',
    implementation: 'partial',
    tests: [],
  }
  const report = v1Report(scope, scope.original, [...rows, leaf])
  expect(report.errors).toEqual([])
  expect(report.dependencies).toEqual(['SHARED'])
  expect(report.blocked).toHaveLength(407)
  const change = (id: string, patch: Partial<(typeof rows)[number]>) =>
    v1Report(
      scope,
      scope.original,
      rows.map((row) => (row.id === id ? { ...row, ...patch } : row)),
    )
  expect(change('PD-70', { implementation: 'partial', tests: [{ title: 'A01 new behavior' }] }).errors).toEqual([])
  expect(change('PD-70', { release: 'ready' }).errors.length).toBeGreaterThan(0)
  expect(change('SH-01', { tests: [] }).errors.length).toBeGreaterThan(0)
  expect(change('PD-70', { id: 'SH-01' }).errors.length).toBeGreaterThan(0)
})
