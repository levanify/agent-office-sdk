import { expect, it } from 'vitest'
import { scopeAt } from '../../factory/expanded/catalog.ts'
import { reviewTest } from '../../factory/expanded/proof.ts'
import { ourRepository } from './small-repository.ts'

const load = async () => {
  const scopes = await import('../../factory/expanded/v1.ts')
  expect(scopes).toHaveProperty('firstReleaseAt')
  expect(scopes).toHaveProperty('releaseReport')
  return scopes
}
const decision = {
  decided: '2026-12-23',
  products: ['SH-'],
  preview: { why: 'PDF editing may change', starts: ['PD-', 'CMD-PDF-'], families: ['Office'] },
  leftOut: [{ why: 'Macros never run', ids: ['SH-81'] }],
}
const row = (id: string, parents: readonly string[] = [], missing: readonly string[] = []) => ({
  id,
  family: id.startsWith('XL') ? 'Office' : 'Benchmark',
  parents,
  missing,
})

it('M04 places every registered row in version 1, preview or left out, and holds version 1 by default [cap:WORK-G1]', async () => {
  const { firstReleaseAt, placeOf } = await load()
  const release = await firstReleaseAt(ourRepository),
    specs = await scopeAt(ourRepository)
  const places = new Map(specs.map((spec) => [spec.id, placeOf(release, spec)]))
  const roadmap = specs.filter(({ family }) => family === 'Benchmark' || family === 'Additional')
  const count = (start: string, place: string): number =>
    roadmap.filter(({ id }) => id.startsWith(start) && places.get(id) === place).length
  expect([count('SH-', 'version 1'), count('DO-', 'version 1'), count('SL-', 'version 1')]).toEqual([82, 73, 66])
  expect([count('BO-', 'preview'), count('RT-', 'preview'), count('PD-', 'preview')]).toEqual([0, 0, 70])
  expect(roadmap.filter(({ id }) => places.get(id) === 'left out').map(({ id }) => id)).toEqual(['SH-81'])
  for (const id of ['ACTION-FETCH', 'WORK-S1', 'GROUP-U01', 'TC01', 'B01', 'FN-ABS', 'CMD-DECK-ADD-SLIDE'])
    expect(places.get(id)).toBe('version 1')
  for (const id of ['CMD-PDF-BATES', 'XL04', 'EXCEL-REFRESH']) expect(places.get(id)).toBe('preview')
  expect(placeOf(release, { id: 'NEW-ROW', family: 'Extension' })).toBe('version 1')
  expect(reviewTest('packages/checks/src/factory/first-release.test.ts')).toBe(true)
})

it('M04 holds version 1 for its own rows and their children and reports open previews apart [cap:WORK-G1]', async () => {
  const { releaseReport } = await load()
  const rows = [
    row('ACTION'),
    row('SH-01', ['ACTION']),
    row('CMD-SHEET', ['SH-01']),
    row('SH-81', [], ['implementation']),
    row('PD-01', [], ['native proof']),
    row('PD-02'),
    row('CMD-PDF-ONE', ['ACTION', 'PD-02'], ['red proof']),
    row('XL01', ['SH-01'], ['native proof']),
  ]
  const ready = releaseReport(decision, rows)
  expect(ready).toEqual({
    errors: [],
    version: ['ACTION', 'SH-01', 'CMD-SHEET'],
    blocked: [],
    preview: ['PD-01', 'PD-02', 'CMD-PDF-ONE', 'XL01'],
    previewOpen: ['PD-01', 'PD-02', 'CMD-PDF-ONE', 'XL01'],
    leftOut: [{ id: 'SH-81', why: 'Macros never run' }],
  })
  const open = (id: string) =>
    releaseReport(
      decision,
      rows.map((one) => (one.id === id ? { ...one, missing: ['full run'] } : one)),
    ).blocked
  expect(open('CMD-SHEET')).toEqual(['ACTION', 'SH-01', 'CMD-SHEET'])
  expect(open('ACTION')).toEqual(['ACTION'])
  expect(releaseReport(decision, [...rows, row('NEW', [], ['behavior'])]).blocked).toEqual(['NEW'])
})

it('M04 refuses a release decision that names an unknown row, a row twice or nothing at all [cap:WORK-G1]', async () => {
  const { releaseReport } = await load()
  const rows = [row('SH-01'), row('SH-81'), row('PD-01'), row('CMD-PDF-ONE'), row('XL01')]
  expect(releaseReport(decision, rows).errors).toEqual([])
  expect(releaseReport(decision, rows.slice(0, 1)).errors.join(' ')).toContain('SH-81')
  const twice = { ...decision, leftOut: [...decision.leftOut, { why: 'Again', ids: ['SH-81'] }] }
  expect(releaseReport(twice, rows).errors.join(' ')).toContain('SH-81')
  const both = { ...decision, leftOut: [{ why: 'Both', ids: ['SH-81', 'PD-01'] }] }
  expect(releaseReport(both, rows).errors.join(' ')).toContain('PD-01')
  expect(releaseReport({ ...decision, products: ['ZZ-'] }, rows).errors.join(' ')).toContain('ZZ-')
  expect(releaseReport(decision, []).errors.length).toBeGreaterThan(0)
})
