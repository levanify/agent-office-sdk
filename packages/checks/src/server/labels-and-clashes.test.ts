import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { joinedTypes, type Office, type Reply } from '@office/server'
import { giving, isRefusal, type Refusal } from '@office/core'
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
  Clash = giving({
    item: Schema.String,
    place: Schema.String,
    why: Schema.String,
    choices: Schema.Array(Schema.String),
  })
type Edit = Readonly<Record<string, unknown>>
const type = (at: string, value: string | number): Edit => ({ edit: 'setCells', at: `Sheet1!${at}`, values: [[value]] })
const plan: readonly Edit[] = [
  {
    edit: 'setCells',
    at: 'Sheet1!A1',
    values: [
      ['=IF(B23=1,"Revenue, USD million","Revenue, EUR thousand")', null, null, null],
      ['Region', '="FY"&B24', 'FY30', 'State'],
      ['EMEA', 100, 110, '=IF(B23=1,"Actual","Forecast")'],
      ['AMER', 200, 230, 'Actual'],
      ['Total', '=SUM(B3:B4)', '=SUM(C3:C4)', null],
    ],
  },
  {
    edit: 'setCells',
    at: 'Sheet1!A20',
    values: [
      ['Inputs', null],
      ['Case', 1],
      ['Case used', '=B21'],
      ['Case shown', '=B22'],
      ['Year', 26],
    ],
  },
  {
    edit: 'setCells',
    at: 'Sheet1!A10',
    values: [
      ['="Sites in "&2000+B24', null],
      ['Where', 'Count'],
      ['Paris', 3],
      ['Lyon', 4],
    ],
  },
]
const moves: readonly (readonly [string, Edit, Edit, string, string])[] = [
  ['a unit, through inputs three steps away', type('B21', 2), type('C4', 777), 'C4', 'A1'],
  ['a heading, through its year', type('B24', 27), type('B4', 777), 'B4', 'B2'],
  ['a title with the year in it', type('B24', 27), type('B12', 777), 'B12', 'A10'],
  ['a state in the same line', type('B21', 2), type('C3', 777), 'C3', 'D3'],
  [
    'a unit that is written as a formula for the first time',
    type('D1', '="in EUR thousand"'),
    type('C4', 777),
    'C4',
    'D1',
  ],
]
describe('a number under a label that a formula makes', () => {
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
  const planned = async (): Promise<string> => {
    const id = idIn(await acme.boss.do('create', { type: 'spreadsheet', title: 'Plan', in: acme.shared }))
    await acme.boss.edit(id, plan)
    return id
  }
  const valueAt = async (id: string, at: string): Promise<unknown> =>
    listIn(await acme.boss.read(id, { place: `Sheet1!${at}` }), 'cells', Schema.Array(Cell))[0]?.[0]?.value
  const looked = async (who: Caller, id: string): Promise<(edits: readonly Edit[]) => Promise<Reply | Refusal>> => {
    const look = await who.read(id, { place: 'Sheet1!K60' }),
      base = numberIn(look)
    return (edits) =>
      who.send('edit', {
        id,
        changeId: who.changeId(),
        request: idIn(look, 'request'),
        seen: [idIn(look, 'seen')],
        reliedOn: [idIn(look, 'seen')],
        baseRevision: base,
        edits,
      })
  }
  const merging = async (id: string, draft: string) => {
    const merge = () => acme.boss.do('merge', { id, draft, baseRevision: 2 }),
      first = await merge()
    return {
      first,
      merge,
      clashes: listIn(await acme.boss.do('fetch', { id, what: 'draft', draft, limit: 100 }), 'clashes', Clash),
    }
  }

  for (const [says, label, number, at, labelAt] of moves) {
    it(`L03 asks whoever moves ${says}, after somebody else typed a number under it`, async () => {
      const id = await planned(),
        edit = await looked(ours, id),
        was = await valueAt(id, labelAt)
      await theirs.edit(id, [number])
      expect(await edit([label])).toMatchObject({ refused: 'changed_since' })
      expect([await valueAt(id, labelAt), await valueAt(id, at)]).toEqual([was, 777])
    })
    it(`L03 asks whoever types a number under ${says}, after somebody else moved it`, async () => {
      const id = await planned(),
        edit = await looked(ours, id)
      await theirs.edit(id, [label])
      expect(await edit([number])).toMatchObject({ refused: 'changed_since' })
      expect(await valueAt(id, at)).not.toBe(777)
    })
    it(`L03 asks before a merge moves ${says} over a number of somebody else`, async () => {
      const id = await planned(),
        draft = idIn(await ours.edit(id, [label], { draft: 'new' }), 'draft'),
        was = await valueAt(id, labelAt)
      await theirs.edit(id, [number])
      const { first, merge, clashes } = await merging(id, draft)
      expect(first).toMatchObject({ status: 'needs_review' })
      expect(await valueAt(id, labelAt)).toBe(was)
      await acme.boss.do('decide', { id: draft, decisions: clashes.map(({ item }) => ({ item, choice: 'draft' })) })
      expect(await merge()).toMatchObject({ status: 'merged' })
      expect([(await valueAt(id, labelAt)) === was, await valueAt(id, at)]).toEqual([false, 777])
    })
    it(`L03 asks before a merge puts a number under ${says}, which somebody else has moved`, async () => {
      const id = await planned(),
        draft = idIn(await ours.edit(id, [number], { draft: 'new' }), 'draft')
      await theirs.edit(id, [label])
      expect((await merging(id, draft)).first).toMatchObject({ status: 'needs_review' })
      expect(await valueAt(id, at)).not.toBe(777)
    })
  }
  it.each<readonly [string, Edit, Edit]>([
    ['a calculated number under an unchanged label', type('B3', 150), type('C4', 777)],
    ['the heading of the next column', type('B24', 27), type('C4', 777)],
    ['the title of another table', type('B24', 27), type('C3', 777)],
    ['a unit over another table', type('B21', 2), type('B12', 777)],
  ])('L03 saves both without a question when only %s moves', async (_, one, other) => {
    const id = await planned(),
      edit = await looked(ours, id),
      also = await planned(),
      more = await looked(ours, also)
    await theirs.edit(id, [other])
    expect(await edit([one])).toMatchObject({ status: 'done' })
    await theirs.edit(also, [one])
    expect(await more([other])).toMatchObject({ status: 'done' })
  })
  it('L03 never asks somebody who is alone in a file, and tells every label that moved', async () => {
    const id = await planned(),
      edit = await looked(ours, id),
      moved = await edit([type('C4', 5), type('B21', 2)])
    expect(moved).toMatchObject({ status: 'done' })
    const told = isRefusal(moved)
      ? []
      : listIn(
          moved,
          'changes',
          giving({ place: Schema.String, was: Schema.optional(Schema.Unknown), now: Schema.optional(Cell) }),
        )
    expect(told.map((c) => [c.place, c.now?.value])).toEqual(
      expect.arrayContaining([
        ['Sheet1!A1', 'Revenue, EUR thousand'],
        ['Sheet1!D3', 'Forecast'],
      ]),
    )
    for (const next of [[type('C4', 777)], [type('B24', 28), type('B3', 9)], [type('B4', 8)]])
      expect(await edit(next)).toMatchObject({ status: 'done' })
  })
})
