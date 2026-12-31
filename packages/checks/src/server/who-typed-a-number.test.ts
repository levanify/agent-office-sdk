import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { given, openFiles, sent, type Files } from './changed-in-office.ts'
import { agentOf, idIn, joins, listIn, type Caller } from './test-office.ts'

const Step = giving({
  place: Schema.String,
  from: Schema.String,
  value: Schema.optional(Schema.String),
  state: Schema.optional(Schema.String),
  by: Schema.optional(Schema.String),
  when: Schema.optional(Schema.String),
})
type Step = typeof Step.Type

describe('where a number without a source comes from', () => {
  let files: Files, boss: Caller, into: string
  beforeAll(async () => {
    files = await openFiles()
    boss = files.boss
    into = files.acme.shared
  }, 400_000)
  afterAll(async () => {
    await files.close()
  }, 60_000)
  const typed = async (id: string, who = boss): Promise<readonly Step[]> =>
      listIn(await who.do('fetch', { id, what: 'trace', only: 'no_source' }), 'sources', Step),
    authors = (steps: readonly Step[]): readonly unknown[] => steps.map((s) => [s.value, s.by])
  const made = async (type: string, edits: readonly Readonly<Record<string, unknown>>[]): Promise<string> => {
    const id = idIn(await boss.do('create', { type, title: type, in: into }))
    await boss.edit(id, edits)
    return id
  }

  it('L05 L08 names who typed each number of a model and when, also after a sort, an undo and an insert by others', async () => {
    const { mia } = files,
      id = await made('spreadsheet', [
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['Region', 'Amount'],
            ['North', 120],
            ['East', 100],
            ['South', 80],
          ],
        },
      ])
    await mia.edit(id, [{ edit: 'setCells', at: 'Sheet1!B3', values: [[90]] }])
    expect(authors(await typed(id))).toEqual([
      ['120', 'boss'],
      ['90', 'mia'],
      ['80', 'boss'],
    ])
    await boss.edit(id, [
      { edit: 'sort', range: 'Sheet1!A1:B4', by: [{ column: 'Region' }] },
      { edit: 'insertRows', before: 'Sheet1!2', count: 1 },
    ])
    expect(authors(await typed(id))).toEqual([
      ['90', 'mia'],
      ['120', 'boss'],
      ['80', 'boss'],
    ])
    const wrong = await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B3', values: [[1]] }])
    await boss.do('undo', { of: [idIn(wrong, 'change')] })
    const [first] = await typed(id)
    expect(first).toMatchObject({
      value: '90',
      by: 'mia',
      from: 'Typed here by mia, without a source',
      state: 'no_source',
    })
    expect(Math.abs(Date.parse(first?.when ?? '') - Date.now())).toBeLessThan(600_000)
    expect(JSON.stringify(await typed(id))).not.toMatch(/"at":/)
    const viewer = await joins(files.office, files.acme, 'vera', 'viewer')
    expect((await typed(id, viewer)).map((s) => s.by)).toEqual([undefined, undefined, undefined])
  }, 400_000)
  it('L05 L08 does the same for the words of a deck and a document, and lists the numbers of a chart', async () => {
    const agent = await agentOf(boss),
      chart = {
        data: {
          labels: ['North', 'East'],
          series: [
            { name: 'Amount', values: [11, 22] },
            { name: 'Costs', values: [3, 4] },
          ],
        },
      }
    const deck = await made('deck', [
        { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Growth of 12%' },
        { edit: 'addChart', on: 'Slide 1', kind: 'column', ...chart },
      ]),
      memo = await made('document', [
        { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Tax is 21%' }, { paragraph: 'Debt is 40' }] },
      ])
    await agent.edit(deck, [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'Growth of 13%' }])
    await files.mia.edit(memo, [{ edit: 'setText', at: 'paragraph 2', text: 'Debt is 41' }])
    const [growth, inChart] = await typed(deck)
    expect([growth?.value, inChart?.value, inChart?.by]).toEqual(['13%', 'Amount 11, 22, Costs 3, 4', 'boss'])
    expect(growth?.by).toContain(', for boss')
    expect(authors(await typed(memo))).toEqual([
      ['21%', 'boss'],
      ['41', 'mia'],
    ])
    const book = idIn(await boss.do('create', { type: 'document', title: 'With a chart', in: into }))
    await boss.edit(book, [{ edit: 'addChart', where: 'end', kind: 'column', ...chart }])
    expect((await typed(book)).map((s) => s.value)).toEqual(['Amount 11, 22, Costs 3, 4'])
  }, 400_000)
  it('L05 F10 says that a number came with an uploaded file, and that nobody knows who typed it there', async () => {
    const id = await made('spreadsheet', [
        {
          edit: 'setCells',
          at: 'Sheet1!A1',
          values: [
            ['North', 120],
            ['East', 100],
          ],
        },
      ]),
      back = idIn(
        await files.mia.do('create', {
          type: 'spreadsheet',
          title: 'Old',
          in: into,
          asNew: true,
          from: await sent(files.mia, 'Old.xlsx', await given(boss, id)),
        }),
      )
    await boss.edit(back, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[101]] }])
    expect(await typed(back)).toMatchObject([
      {
        value: '120',
        by: 'mia',
        from: 'In the file "Old.xlsx" that mia uploaded, without a source. We cannot know who typed it',
      },
      { value: '101', by: 'boss' },
    ])
  }, 400_000)
})
