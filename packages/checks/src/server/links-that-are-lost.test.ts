import { giving, isRefusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { afterAll, beforeAll, beforeEach, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { idIn, listIn } from './test-office.ts'
import { agentsOffice, type AgentsOffice, type WorkingAgent } from './working-agent.ts'

const Said = giving({ text: Schema.String }),
  Cell = giving({ value: Schema.optional(Schema.Unknown), error: Schema.optional(Schema.String) }),
  Step = giving({
    place: Schema.String,
    value: Schema.optional(Schema.String),
    lastKnown: Schema.optional(Schema.String),
    state: Schema.optional(Schema.String),
  }),
  Stale = giving({ place: Schema.String, state: Schema.String })
const textIn = (bytes: Uint8Array): string => {
  const parts = OfficePackage.open(bytes)
  return parts.paths
    .filter((p) => /^(ppt\/(slides|charts)|word|xl\/worksheets)\/[^/]*\.xml$/.test(p))
    .map((p) => parts.text(p) ?? '')
    .join('\n')
}
const numbersLeft = (text: string): readonly string[] =>
  [...text.matchAll(/.{0,80}(8,?431|16,?862).{0,30}/g)].map(([found]) => found)

describe('a number whose source is gone', () => {
  let office: AgentsOffice, agent: WorkingAgent
  beforeAll(async () => {
    office = await agentsOffice()
  }, 200_000)
  beforeEach(async () => {
    agent = await office.agentFor(office.acme.boss)
  }, 60_000)
  afterAll(async () => {
    await office.close()
  }, 60_000)
  const textOf = async (id: string, more: Readonly<Record<string, unknown>> = {}): Promise<string> =>
    listIn(await agent.reads(id, undefined, more), 'text', Said)
      .map((t) => t.text)
      .join(' ')
  const valuesOf = async (id: string): Promise<readonly unknown[]> =>
    listIn(await agent.reads(id, 'Sheet1!B1:B2'), 'cells', Schema.Array(Cell))
      .flat()
      .map((c) => c.value ?? c.error)
  async function files() {
    const into = { in: office.acme.shared },
      model = await agent.makes(
        'spreadsheet',
        'Source',
        [
          {
            edit: 'setCells',
            at: 'Sheet1!A1',
            values: [
              ['Net debt', 8431],
              ['Tax', 17],
            ],
          },
        ],
        into,
      )
    const deck = await agent.makes(
      'deck',
      'Deck',
      [
        { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Net debt DEBT' },
        { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: 'DEBT' }, artifact: model, address: 'Sheet1!B1' },
        {
          edit: 'addChart',
          on: 'Slide 1',
          kind: 'column',
          data: { artifact: model, labels: 'Sheet1!A1:A2', series: [{ name: 'Amount', values: 'Sheet1!B1:B2' }] },
        },
      ],
      into,
    )
    const memo = await agent.makes(
      'document',
      'Memo',
      [
        { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Net debt DEBT' }] },
        { edit: 'linkTo', at: 'paragraph 1', part: { find: 'DEBT' }, artifact: model, address: 'Sheet1!B1' },
      ],
      into,
    )
    const second = await agent.makes(
      'spreadsheet',
      'Second',
      [
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Debt', null],
            ['Twice', '=B1*2'],
          ],
        },
        { edit: 'linkTo', at: 'Sheet1!B1', artifact: model, address: 'Sheet1!B1' },
      ],
      into,
    )
    return { model, deck, memo, second }
  }
  const officeOf = async (id: string): Promise<string> =>
    textIn(await agent.bytesOf(await agent.does('download', { id, format: 'office' })))

  it('L02 F03 shows no number when its cells are deleted or its file is in the bin, in text, charts, cells, downloads and search, and shows it again when they come back', async () => {
    const { model, deck, memo, second } = await files()
    expect([await textOf(deck), await textOf(memo), await valuesOf(second)]).toEqual([
      expect.stringContaining('Net debt 8431'),
      expect.stringContaining('Net debt 8431'),
      [8431, 16862],
    ])
    const shown = async (): Promise<void> => {
      for (const id of [deck, memo]) {
        expect(await textOf(id)).toContain('Net debt [number missing]')
        expect(numbersLeft(await officeOf(id))).toEqual([])
      }
      expect(await valuesOf(second)).toEqual(['#REF!', '#REF!'])
      expect(numbersLeft(await officeOf(second))).toEqual([])
      for (const id of [deck, memo, second]) {
        const steps = listIn(await agent.does('fetch', { id, what: 'trace', only: 'linked' }), 'sources', Step)
        expect(steps.map((s) => [s.state, s.value])).toEqual(steps.map(() => ['gone', undefined]))
        expect(
          listIn(await agent.does('download', { id, format: 'office' }), 'notCurrent', Stale).filter(
            (n) => n.state === 'gone',
          ).length,
        ).toBeGreaterThan(0)
      }
      await office.its.office.care.run()
      expect(JSON.stringify(await agent.does('search', { query: '8431' }))).not.toContain('Net debt 8431')
    }
    const removed = await agent.edits(model, [{ edit: 'deleteRows', rows: 'Sheet1!1:2' }])
    await shown()
    await agent.does('undo', { of: [idIn(removed, 'change')] })
    expect([await textOf(deck), await textOf(memo), await valuesOf(second)]).toEqual([
      expect.stringContaining('Net debt 8431'),
      expect.stringContaining('Net debt 8431'),
      [8431, 16862],
    ])
    await office.acme.boss.approve(
      await office.acme.boss.send('delete', { id: model, changeId: office.acme.boss.changeId() }),
    )
    await shown()
  }, 240_000)
  it('L02 C05 says that a chart is not current when a part of its cells was deleted, and when they were sorted', async () => {
    const { model, deck } = await files(),
      states = async (): Promise<readonly unknown[]> =>
        listIn(await agent.does('fetch', { id: deck, what: 'trace', only: 'linked' }), 'sources', Step)
          .filter((s) => s.place.includes('Chart'))
          .map((s) => s.state),
      fresh = (): Promise<unknown> => agent.edits(deck, [{ edit: 'updateLinks', links: 'all' }])
    await agent.edits(model, [{ edit: 'sort', range: 'Sheet1!A1:B2', by: [{ column: 'B' }], headings: false }])
    expect(await states()).toEqual(['changed', 'changed'])
    await agent.reads(deck)
    await fresh()
    expect(await states()).toEqual(['current', 'current'])
    expect(await officeOf(deck)).toMatch(/<c:pt idx="0"><c:v>17<\/c:v><\/c:pt><c:pt idx="1"><c:v>8431</)
    await agent.edits(model, [{ edit: 'deleteRows', rows: 'Sheet1!2:2' }])
    expect(await states()).toEqual(['changed', 'changed'])
  }, 240_000)
  it('L02 does not turn a number into ordinary text when its source is gone', async () => {
    const { model, deck, memo, second } = await files()
    await agent.edits(model, [{ edit: 'deleteRows', rows: 'Sheet1!1:1' }])
    for (const [id, edit] of [
      [deck, { edit: 'removeLink', at: 'Slide 1/Title 1/link 1' }],
      [memo, { edit: 'removeLink', at: 'paragraph 1/link 1' }],
      [second, { edit: 'removeLink', at: 'Sheet1!B1' }],
    ] as const) {
      await agent.reads(id)
      const ended = await agent.triesEdits(id, [edit])
      expect(isRefusal(ended) && ended.message).toContain('missing in its source')
    }
  }, 120_000)
  it('L02 H03 traces nothing for linked numbers whose shape, table or paragraph was deleted', async () => {
    const { deck, memo } = await files(),
      asked = (id: string) => agent.does('fetch', { id, what: 'trace', only: 'linked' })
    await agent.edits(deck, [{ edit: 'deleteShapes', shapes: ['Slide 1/Title 1'] }])
    await agent.edits(memo, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Left over' }] },
      { edit: 'deleteBlocks', blocks: ['paragraph 1'], linksMayGo: true },
    ])
    expect(listIn(await asked(deck), 'sources', Step).map((x) => x.state)).toEqual(['current', 'current'])
    expect(listIn(await asked(memo), 'sources', Step)).toEqual([])
  }, 120_000)
})
