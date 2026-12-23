import { expect, it } from 'vitest'
import { missingRows, sharedTests, type Shared } from '../../factory/expanded/missing-rows.ts'
import { reviewSource, reviewTest } from '../../factory/expanded/proof.ts'
import { firstReleaseAt, v1At } from '../../factory/expanded/v1.ts'
import { ourRepository } from './small-repository.ts'

const named = [
  'SH-46-EXT',
  'SH-47-EXT',
  'SH-60-EXT',
  'DO-09-EXT',
  'DO-33-EXT',
  'DO-40-EXT',
  'DO-51-EXT',
  'DO-53-EXT',
  'SL-05-EXT',
  'SL-06-EXT',
  'SL-36-EXT',
  'SL-48-EXT',
  'SL-64-EXT',
  'SL-66-EXT',
]
const own = { file: 'packages/a.test.ts', title: 'N02 adds a column' }
const row = (id: string, implementation = 'unassessed') => ({ id, family: 'Additional', implementation })
const without = named.map((id) => row(id))
type Release = Awaited<ReturnType<typeof firstReleaseAt>>
const see = async (rows: readonly ReturnType<typeof row>[], shared?: Shared, leftOut?: Release['leftOut']) => {
  const release = await firstReleaseAt(ourRepository)
  return missingRows({ ...release, leftOut: leftOut ?? release.leftOut }, (await v1At(ourRepository)).active, {
    rows,
    shared: shared ?? new Map(named.map((id) => [id, [own]])),
    titles: [own],
  })
}

it('M04 names every newly active feature without a row, apart for version 1 and preview [cap:WORK-G1]', async () => {
  const { errors, missing } = await see([
    ...without,
    row('PD-70'),
    row('BO-30'),
    row('PD-60', 'partial'),
    row('SH-32', 'implemented'),
  ])
  expect(errors).toEqual([])
  expect(missing.filter(({ place }) => place === 'preview')).toEqual([
    { id: 'PD-70', place: 'preview', why: undefined, tests: [] },
    { id: 'BO-30', place: 'preview', why: undefined, tests: [] },
  ])
  expect(missing.filter(({ place }) => place === 'version 1')).toEqual(
    named.map((id) => ({ id, place: 'version 1', why: undefined, tests: [own] })),
  )
})

it('M04 refuses a fifteenth feature of Sheets, Documents or Decks without a row [cap:WORK-G1]', async () => {
  for (const id of ['SH-61-EXT', 'DO-70', 'SL-60']) {
    expect((await see([...without, row(id, 'partial')])).errors).toEqual([])
    const shared = new Map([...named, id].map((one) => [one, [own]]))
    const { errors, missing } = await see([...without, row(id)], shared)
    expect(errors).toEqual([id + ' has no row and is not one of the 14 features that share the row of another'])
    expect(missing.some((one) => one.id === id)).toBe(true)
  }
})

it('M04 refuses one of the 14 names without its tests, and when it has a row of its own [cap:WORK-G1]', async () => {
  const others = named.slice(1).map((id): [string, readonly (typeof own)[]] => [id, [own]])
  expect((await see(without, new Map(others))).errors).toEqual(['SH-46-EXT has no row and names no test'])
  const gone = { ...own, title: 'N02 is gone' }
  expect((await see(without, new Map([...others, ['SH-46-EXT', [gone]]]))).errors).toEqual([
    'SH-46-EXT has no row and names a missing test: ' + gone.title,
  ])
  expect((await see([row('SH-46-EXT', 'partial'), ...without.slice(1)])).errors).toEqual([
    'SH-46-EXT has a row now and needs no exception',
  ])
})

it('M04 names the running of macros as left out with its reason, and refuses any other left out feature [cap:WORK-G1]', async () => {
  const why = 'Macros stay in the file and never run.',
    { errors, missing } = await see([...without, row('SH-81')])
  expect(errors).toEqual([])
  expect(missing.at(-1)).toEqual({ id: 'SH-81', place: 'left out', why, tests: [] })
  for (const id of ['SH-80', 'DO-70', 'SL-60'])
    expect((await see([...without, row(id)], undefined, [{ why, ids: ['SH-81', id] }])).errors).toEqual([
      id + ' has no row and is not one of the 14 features that share the row of another',
    ])
  expect((await see([...without, row('SH-81')], undefined, [])).errors).toHaveLength(1)
})

it('M04 finds a test in the beta decision for each of the 14 features [cap:WORK-G1]', async () => {
  const shared = await sharedTests(ourRepository)
  expect(named.filter((id) => (shared.get(id) ?? []).length === 0)).toEqual([])
})

it('M04 asks for new evidence when a rule about missing rows or corrected failures changes [cap:WORK-G1]', () => {
  for (const name of ['missing-rows', 'corrected'])
    expect([name, reviewSource('packages/checks/factory/expanded/' + name + '.ts')]).toEqual([name, true])
  for (const name of ['missing-rows', 'corrected-failures'])
    expect([name, reviewTest('packages/checks/src/factory/' + name + '.test.ts')]).toEqual([name, true])
})
