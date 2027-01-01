import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { joinedTypes, type Office } from '@office/server'
import {
  agentOf,
  company,
  idIn,
  joins,
  listIn,
  makePlace,
  numberIn,
  openOffice,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url),
  Cell = giving({ value: Schema.optional(Schema.Unknown) }),
  Clash = giving({ place: Schema.String })
const type = (at: string, value: number) => ({ edit: 'setCells', at: `Sheet1!${at}`, values: [[value]] })
const batches = [
  ['rows inserted above', [{ edit: 'insertRows', before: 'Sheet1!2', count: 3 }, type('B5', 5)], 'B8', 'B5'],
  ['rows deleted above', [{ edit: 'deleteRows', rows: 'Sheet1!2:3' }, type('B5', 5)], 'B3', 'B5'],
  ['a column inserted before', [{ edit: 'insertColumns', before: 'Sheet1!A', count: 1 }, type('B5', 5)], 'C5', 'B5'],
  [
    'a block over rows that were inserted',
    [
      { edit: 'insertRows', before: 'Sheet1!3', count: 2 },
      {
        edit: 'setCells',
        at: 'Sheet1!A4',
        values: [
          [1, 2],
          [3, 5],
          [6, 7],
        ],
      },
    ],
    'B7',
    'B5',
  ],
] as const
describe('a batch that moves rows and then writes a cell that somebody else has changed', () => {
  let place: Place, office: Office, acme: Company, ours: Caller, theirs: Caller
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place, { types: await joinedTypes(fontFolder) })
    acme = await company(office, 'acme')
    ours = await agentOf(acme.boss)
    theirs = await agentOf(await joins(office, acme, 'mia', 'editor'))
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const plan = async (): Promise<string> => {
    const id = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Plan', in: acme.shared }))
    await acme.boss.edit(id, [
      { edit: 'setCells', at: 'Sheet1!A1', values: Array.from({ length: 8 }, (_, i) => [i + 1, 10 * (i + 1)]) },
    ])
    return id
  }
  const numberAt = async (id: string, at: string): Promise<unknown> =>
    listIn(await acme.boss.read(id, { place: `Sheet1!${at}` }), 'cells', Schema.Array(Cell))[0]?.[0]?.value

  for (const [says, edits, , there] of batches)
    it(`E03 asks an agent before it overwrites the number of another agent: ${says}`, async () => {
      const id = await plan(),
        base = numberIn(await ours.read(id)),
        look = await ours.read(id, { place: 'Sheet1!A1:A2' })
      await theirs.edit(id, [type('B5', 777)])
      expect(
        await ours.send('edit', {
          id,
          changeId: ours.changeId(),
          request: idIn(look, 'request'),
          seen: [idIn(look, 'seen')],
          reliedOn: [idIn(look, 'seen')],
          baseRevision: base,
          edits,
        }),
      ).toMatchObject({ refused: 'changed_since' })
      expect(await numberAt(id, there)).toBe(777)
    })
  for (const [says, edits, after] of batches)
    it(`E09 asks before a draft is merged over the number of somebody else: ${says}`, async () => {
      const id = await plan(),
        draft = idIn(await ours.edit(id, edits, { draft: 'new' }), 'draft')
      await theirs.edit(id, [type('B5', 777)])
      const merge = () => acme.boss.do('merge', { id, draft, baseRevision: 2 })
      expect(await merge()).toMatchObject({ status: 'needs_review' })
      const clashes = listIn(
        await acme.boss.do('fetch', { id, what: 'draft', draft, limit: 100 }),
        'clashes',
        giving({
          ...Clash.schema.fields,
          item: Schema.String,
          main: Schema.optional(Cell),
          draft: Schema.optional(Cell),
        }),
      )
      expect(clashes.map(({ main, draft: drafted }) => [main?.value, drafted?.value])).toContainEqual([777, 5])
      expect(await numberAt(id, 'B5')).toBe(777)
      await acme.boss.do('decide', { id: draft, decisions: clashes.map(({ item }) => ({ item, choice: 'main' })) })
      expect(await merge()).toMatchObject({ status: 'merged' })
      expect(await numberAt(id, after)).toBe(777)
    })
})
