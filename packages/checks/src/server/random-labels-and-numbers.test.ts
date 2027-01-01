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
  Cell = giving({ value: Schema.optional(Schema.Unknown) })
type Edit = Readonly<Record<string, unknown>>
type Random = (most: number) => number
const type = (at: string, value: string | number): Edit => ({
    edit: 'setCells',
    at: `Sheet1!${at}`,
    values: [[value]],
  }),
  columns = 'ABCD'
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
    at: 'Sheet1!A10',
    values: [
      ['="Sites in "&2000+B24', null],
      ['Where', 'Count'],
      ['Paris', 3],
      ['Lyon', 4],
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
]
const numbers = ['B3', 'C3', 'B4', 'C4', 'B12', 'B13'],
  movers: readonly (readonly [string, readonly (string | number)[]])[] = [
    ['B21', [1, 2, 3]],
    ['B24', [26, 27]],
    ['B22', ['=B21+1', 1, 2, '=B21']],
    ['A1', ['="Revenue, USD million"', '="Revenue, "&C2', 'Revenue, EUR thousand']],
    ['B2', ['="FY"&B21', 'FY26', '="FY"&2000+B24']],
    ['D3', ['=D4', '="Plan"', 'Actual']],
    ['A10', ['="Sites, in "&IF(B21=1,"units","thousands")', '=A20']],
    ['C3', [9]],
    ['B13', [5]],
  ]
function randomFrom(seed: number): Random {
  let state = seed
  return (most) => {
    state = (state * 48_271) % 2_147_483_647
    return state % most
  }
}
function pickFrom<T>(list: readonly T[], random: Random): T {
  const one = list[random(list.length)]
  if (one === undefined) throw new Error('An empty list')
  return one
}
const wordsOver = (cells: readonly (readonly unknown[])[], row: number, column: number): readonly unknown[] => {
  const top = row > 9 ? 10 : 1
  return [cells[top - 1]?.[0], cells[top]?.[column], cells[row - 1]?.[0], cells[row - 1]?.[3]]
}
describe('random numbers under random labels', () => {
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
  const cellsOf = async (id: string): Promise<readonly (readonly unknown[])[]> =>
    listIn(await acme.boss.read(id, { place: 'Sheet1!A1:D28' }), 'cells', Schema.Array(Cell)).map((line) =>
      line.map((c) => c.value),
    )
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

  it.each(Array.from({ length: Number(process.env['PAIRS'] ?? 12) }, (_, i) => i + 1))(
    'L03 a number never ends under other words than its author saw, whoever comes first (pair %i)',
    async (seed) => {
      const random = randomFrom(seed * 7_919),
        at = pickFrom(numbers, random),
        [cell, values] = pickFrom(movers, random),
        [second, others] = pickFrom(movers, random)
      const labels = [
          type(cell, pickFrom(values, random)),
          ...(random(2) === 0 && second !== cell ? [type(second, pickFrom(others, random))] : []),
        ],
        number = [type(at, 777)],
        row = Number(at.slice(1)),
        column = columns.indexOf(at.slice(0, 1))
      const outcomes: string[] = []
      for (const [first, next] of [
        [labels, number],
        [number, labels],
      ] as const) {
        const id = await planned(),
          before = wordsOver(await cellsOf(id), row, column),
          edit = await looked(ours, id)
        await theirs.edit(id, first)
        const said = await edit(next),
          cells = await cellsOf(id),
          after = wordsOver(cells, row, column)
        outcomes.push(isRefusal(said) ? said.refused : 'done')
        if (!isRefusal(said) && cells[row - 1]?.[column] === 777)
          expect({ labels, at, words: after }).toEqual({ labels, at, words: before })
      }
      expect({ labels, at, outcomes }).toEqual({ labels, at, outcomes: [outcomes[0], outcomes[0]] })
    },
    60_000,
  )
})
