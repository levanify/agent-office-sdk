import { giving, isRefusal } from '@office/core'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { idIn, listIn } from './test-office.ts'
import { agentsOffice, type AgentsOffice, type WorkingAgent } from './working-agent.ts'

type Edits = Parameters<WorkingAgent['edits']>[1]
const Said = giving({ text: Schema.String }),
  Step = giving({
    place: Schema.String,
    value: Schema.optional(Schema.String),
    state: Schema.String,
    from: Schema.String,
  })
const regions: Edits = [
  {
    edit: 'setCells',
    at: 'Sheet1!A1',
    values: [
      ['Region', 'Revenue', 'Cost', 'Profit'],
      ['North', 120, 70, '=B2-C2'],
      ['East', 100, 50, '=B3-C3'],
      ['South', 80, 30, '=B4-C4'],
      ['West', 60, 20, '=B5-C5'],
      [null, null, null, null],
      ['Total', '=SUM(B2:B5)', '=SUM(C2:C5)', '=SUM(D2:D5)'],
    ],
  },
]
const shows = (model: string): Edits => [
  { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'North REV and PROFIT, total TOTAL' },
  { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: 'REV' }, artifact: model, address: 'Sheet1!B2' },
  { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: 'PROFIT' }, artifact: model, address: 'Sheet1!D2' },
  { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: 'TOTAL' }, artifact: model, address: 'Sheet1!B7' },
]
interface Pair {
  readonly model: string
  readonly deck: string
  readonly moves: (edits: Edits) => Promise<string>
  readonly undoes: (change: string) => Promise<string>
  readonly says: () => Promise<string>
  readonly states: () => Promise<readonly string[]>
  readonly left: () => Promise<readonly string[]>
  readonly updates: () => Promise<string>
}
const ascending = { edit: 'sort', range: 'Sheet1!A1:D5', by: [{ column: 'Revenue' }] }

describe('a linked number after its model was rearranged', () => {
  let office: AgentsOffice, agent: WorkingAgent
  beforeAll(async () => {
    office = await agentsOffice()
    agent = await office.agentFor(office.acme.boss)
  }, 200_000)
  afterAll(async () => {
    await office.close()
  })
  async function pair(): Promise<Pair> {
    const model = await agent.makes('spreadsheet', 'Model', regions, { in: office.acme.shared }),
      deck = await agent.makes('deck', 'Deck', shows(model), { in: office.acme.shared })
    const says = async () =>
      listIn(await agent.reads(deck, 'Slide 1/Title 1'), 'text', Said)
        .map((t) => t.text)
        .join(' ')
    const traced = async () =>
      listIn(await agent.does('fetch', { id: deck, what: 'trace', only: 'linked' }), 'sources', Step)
    return {
      model,
      deck,
      says,
      moves: async (edits) => idIn(await agent.edits(model, edits), 'change'),
      undoes: async (change) => {
        const done = await agent.does('undo', { of: [change] })
        await agent.reads(model)
        return idIn(done, 'change')
      },
      states: async () => (await traced()).map((s) => s.state),
      left: async () => (await traced()).filter((s) => s.state !== 'current').map((s) => s.place),
      updates: async () => {
        await agent.reads(deck)
        const done = await agent.triesEdits(deck, [{ edit: 'updateLinks', links: 'all' }])
        return isRefusal(done) ? `${done.refused}: ${done.message}` : says()
      },
    }
  }
  const asLinked = 'North 120 and 50, total 360'

  it('L02 follows the number and not its place when rows are sorted, when that is undone, and when it is done again', async () => {
    const { moves, undoes, updates, states } = await pair(),
      sorted = await moves([ascending])
    expect(await states()).toEqual(['current', 'current', 'current'])
    expect(await updates()).toBe(asLinked)
    const undone = await undoes(sorted)
    expect(await updates()).toBe(asLinked)
    await undoes(undone)
    expect(await updates()).toBe(asLinked)
    await moves([{ edit: 'setCells', at: 'Sheet1!B5', values: [[125]] }])
    expect(await updates()).toBe('North 125 and 55, total 365')
  }, 120_000)
  const table = (rows: readonly (readonly unknown[])[]): Edits[number] => ({
    edit: 'setCells',
    at: 'Sheet1!A1',
    values: [['Region', 'Revenue', 'Cost', 'Profit'], ...rows],
  })
  const goesAlong: readonly (readonly [string, Edits, string?])[] = [
    ['rows are put in above it', [{ edit: 'insertRows', before: 'Sheet1!2', count: 2 }]],
    ['a column is put in before it', [{ edit: 'insertColumns', before: 'Sheet1!B:B', count: 1 }]],
    ['another row is deleted', [{ edit: 'deleteRows', rows: 'Sheet1!3:3' }], 'North 120 and 50, total 260'],
    [
      'two other rows change places by cut and paste',
      [
        { edit: 'moveCells', from: 'Sheet1!A4:D4', to: 'Sheet1!H4' },
        { edit: 'moveCells', from: 'Sheet1!A2:D2', to: 'Sheet1!A4' },
        { edit: 'moveCells', from: 'Sheet1!H4:K4', to: 'Sheet1!A2' },
      ],
      'North 120 and 50, total 180',
    ],
    ['the table is cut and pasted', [{ edit: 'moveCells', from: 'Sheet1!A1:D7', to: 'Sheet1!H20' }]],
    [
      'the table is cut and pasted to another sheet',
      [
        { edit: 'addSheet', name: 'Later' },
        { edit: 'moveCells', from: 'Sheet1!A1:D7', to: 'Later!B2' },
      ],
    ],
    ['cells are put in above it', [{ edit: 'insertCells', range: 'Sheet1!A1:D1', shift: 'down' }]],
    [
      'cells above it are deleted',
      [
        { edit: 'insertCells', range: 'Sheet1!A1:D3', shift: 'down' },
        { edit: 'deleteCells', range: 'Sheet1!A1:D2', shift: 'up' },
      ],
    ],
    [
      'its sheet is renamed and moved',
      [
        { edit: 'addSheet', name: 'First' },
        { edit: 'renameSheet', sheet: 'Sheet1', name: 'Regions' },
        { edit: 'moveSheet', sheet: 'Regions', position: 2 },
      ],
    ],
    [
      'rows with formulas are sorted twice',
      [
        { edit: 'sort', range: 'Sheet1!A1:D5', by: [{ column: 'Profit' }] },
        { edit: 'sort', range: 'Sheet1!A1:D5', by: [{ column: 'Region' }] },
      ],
    ],
  ]
  it.each(goesAlong.map(([what, edits, says = asLinked]) => ({ what, edits, says })))(
    'L02 takes the same number when $what',
    async ({ edits, says }) => {
      const { moves, updates } = await pair()
      await moves(edits)
      expect(await updates()).toBe(says)
    },
    120_000,
  )
  const asksAPerson: readonly (readonly [string, Edits, string])[] = [
    [
      'only the column of the numbers is sorted',
      [{ edit: 'sort', range: 'Sheet1!B2:B5', by: [{ column: 'B' }], headings: false }],
      'North 120 and -10, total 360',
    ],
    [
      'the number came back to its old place beside the labels of another',
      [
        { edit: 'sort', range: 'Sheet1!B2:B5', by: [{ column: 'B' }], headings: false },
        { edit: 'moveCells', from: 'Sheet1!A5:D5', to: 'Sheet1!H40' },
        { edit: 'moveCells', from: 'Sheet1!A2:D2', to: 'Sheet1!A5' },
        { edit: 'moveCells', from: 'Sheet1!H40:K40', to: 'Sheet1!A2' },
      ],
      'North 120 and -10, total 60',
    ],
    [
      'the number is moved away from its labels',
      [{ edit: 'moveCells', from: 'Sheet1!B2', to: 'Sheet1!H20' }],
      'North 120 and 50, total 240',
    ],
    [
      'the table is written anew in another order',
      [
        table([
          ['South', 80, 30],
          ['East', 100, 50],
          ['North', 120, 70],
          ['West', 60, 20],
        ]),
      ],
      asLinked,
    ],
  ]
  it.each(asksAPerson)(
    'L02 leaves the number and names it when %s',
    async (_, edits, says) => {
      const { moves, deck, says: text, left } = await pair()
      await moves(edits)
      await agent.reads(deck)
      const reply = await agent.edits(deck, [{ edit: 'updateLinks', links: 'all' }])
      expect(await text()).toBe(says)
      expect(JSON.stringify(reply['notes'])).toContain('other labels stand beside the cell now')
      const asked = await agent.triesEdits(deck, [{ edit: 'updateLinks', links: await left() }])
      expect(isRefusal(asked) && `${asked.refused}: ${asked.message}`).toContain('has other labels beside and above it')
    },
    120_000,
  )
  it('L02 takes a new number that was typed or filled into the same cell', async () => {
    const { moves, updates } = await pair()
    await moves([{ edit: 'fillCells', range: 'Sheet1!B2:C2', direction: 'right' }])
    expect(await updates()).toBe('North 120 and 0, total 360')
    await moves([{ edit: 'fillCells', range: 'Sheet1!B2:B3', direction: 'up' }])
    expect(await updates()).toBe('North 100 and -20, total 340')
  }, 120_000)
})
