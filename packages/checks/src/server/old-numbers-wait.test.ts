import { randomUUID } from 'node:crypto'
import type { Reply } from '@office/server'
import { giving, isRefusal, LocalCopy, type Refusal } from '@office/core'
import { sheet } from '@office/sheet'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { inOffice, sent } from './changed-in-office.ts'
import { goesLive } from './live-person.ts'
import { good, idIn, listIn, matching, saying } from './test-office.ts'
import { agentsOffice, type AgentsOffice, type WorkingAgent } from './working-agent.ts'

const Change = giving({ says: Schema.String, by: Schema.String }),
  State = giving({ state: Schema.String, value: Schema.optional(Schema.Unknown) })
const copies = (to: string) => ({
  edit: 'copyCells',
  from: 'Sheet1!B1:B2',
  to: `Sheet1!${to}`,
  what: 'values',
  oldIsFine: true,
})
describe('a number that is out of date, kept as if it were certain', () => {
  let office: AgentsOffice, agent: WorkingAgent, prices: string
  beforeAll(async () => {
    office = await agentsOffice()
    agent = await office.agentFor(office.acme.boss)
    const made = await agent.makes('spreadsheet', 'Made', [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [10, '=A1*2'],
          [7, '=B1+1'],
        ],
      },
    ])
    const bytes = inOffice(await agent.bytesOf(await agent.does('download', { id: made, format: 'office' })), (text) =>
      text.replace('<f>A1*2</f>', '<f>FDS("price",A1)</f>'),
    )
    prices = await agent.makes('spreadsheet', 'Prices', [], {
      from: await sent(office.acme.boss, 'Prices.xlsx', bytes),
      in: office.acme.shared,
      asNew: true,
    })
    await agent.reads(prices)
    await agent.edits(prices, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[11]] }])
  }, 170_000)
  afterAll(async () => {
    await office.close()
  })
  const stateAt = async (place: string): Promise<readonly unknown[]> =>
    listIn(await office.acme.boss.read(prices, { place }), 'cells', Schema.Array(State))
      .flat()
      .map((c) => [c.state, c.value])
  const newest = async (id: string): Promise<typeof Change.Type | undefined> =>
    listIn(await office.acme.boss.do('fetch', { id, what: 'history' }), 'changes', Change)[0]
  const page = async (reply: Reply | Refusal) =>
    good(
      await office.its.office.settings.approval(
        office.acme.boss.key,
        idIn(good(reply), 'approvalUrl').split('/').at(-1) ?? '',
      ),
    )
  const decides = (reply: Reply, choice: string) => {
    const id = idIn(reply, 'approvalUrl').split('/').at(-1) ?? ''
    return office.acme.boss.send('decide', {
      id,
      decisions: [{ item: id, choice }],
      changeId: office.acme.boss.changeId(),
    })
  }

  it('S19 lets a person decide when an agent says that old numbers are fine, and shows each of them', async () => {
    const waits = await agent.edits(prices, [copies('D1')]),
      { shows } = await page(waits)
    expect(waits).toMatchObject({ status: 'waiting_for_approval', approvalUrl: matching(/approve/) })
    expect(shows).toMatchObject({
      says: saying('"Prices"'),
      items: [
        { name: 'Sheet1!B1', detail: saying('20') },
        { name: 'Sheet1!B2', detail: saying('21') },
      ],
    })
    expect(await stateAt('Sheet1!D1')).toEqual([['empty', undefined]])
    good(await office.acme.boss.approve(waits))
    expect(await stateAt('Sheet1!D1:D2')).toEqual([
      ['typed', 20],
      ['typed', 21],
    ])
    expect((await newest(prices))?.says).toMatch(/old numbers that boss let stand: Sheet1!B1, Sheet1!B2/)
  }, 170_000)
  it('S19 changes nothing when the person says no, or when the file has moved on since', async () => {
    const declined = await agent.edits(prices, [copies('E1')])
    good(await decides(declined, 'decline'))
    const late = await agent.edits(prices, [copies('E1')])
    good(await office.acme.boss.edit(prices, [{ edit: 'setCells', at: 'Sheet1!G1', values: [[1]] }]))
    expect(await decides(late, 'approve')).toMatchObject({ refused: 'changed_since' })
    expect(await stateAt('Sheet1!E1')).toEqual([['empty', undefined]])
    await agent.reads(prices)
  }, 170_000)
  it('S19 asks only where a number is old, and still refuses when nobody said that old is fine', async () => {
    expect(await agent.edits(prices, [{ ...copies('F1'), from: 'Sheet1!A1:A2' }])).toMatchObject({ status: 'done' })
    const { oldIsFine: _said, ...unsaid } = copies('F1'),
      no = await agent.triesEdits(prices, [unsaid])
    expect(isRefusal(no) ? no.refused : 'done').not.toBe('done')
    const several = await agent.edits(prices, [
      { ...copies('H1'), from: 'Sheet1!B1' },
      { edit: 'setCells', at: 'Sheet1!K1', values: [[1]] },
      { ...copies('H2'), from: 'Sheet1!B2' },
    ])
    expect((await page(several)).shows).toMatchObject({ items: [{ name: 'Sheet1!B1' }, { name: 'Sheet1!B2' }] })
  }, 170_000)
  it('S19 counts at once what a person says on our own page, and keeps it in the history', async () => {
    expect(await office.acme.boss.edit(prices, [copies('J1')])).toMatchObject({ status: 'done' })
    expect(await stateAt('Sheet1!J1:J2')).toEqual([
      ['typed', 20],
      ['typed', 21],
    ])
    expect(await newest(prices)).toMatchObject({
      by: 'boss',
      says: saying('old numbers that boss let stand: Sheet1!B1, Sheet1!B2'),
    })
  }, 170_000)
  it('L01 waits in the same way in a document and a deck, for a link, a chart and the end of a link', async () => {
    const old = { artifact: prices, oldIsFine: true },
      memo = await agent.makes('document', 'Memo', [
        { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Price is PRICE' }] },
      ]),
      deck = await agent.makes('deck', 'Deck', [
        { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Price is PRICE' },
      ])
    const linked = { edit: 'linkTo', part: { find: 'PRICE' }, address: 'Sheet1!B1', ...old }
    const asks = [
      [memo, { ...linked, at: 'paragraph 1' }],
      [
        memo,
        { edit: 'setText', at: 'paragraph 1', text: [{ text: 'Now ' }, { linked: { address: 'Sheet1!B2', ...old } }] },
      ],
      [deck, { ...linked, at: 'Slide 1/Title 1' }],
      [deck, { edit: 'addChart', on: 'Slide 1', kind: 'column', data: { ...old, range: 'Sheet1!A1:B2' } }],
    ] as const
    for (const [id, edit] of asks) {
      const waits = await agent.edits(id, [edit])
      expect(waits, edit.edit).toMatchObject({ status: 'waiting_for_approval' })
      expect((await page(waits)).shows, edit.edit).toMatchObject({ items: [{ name: saying('in "Prices"') }] })
    }
    good(await office.acme.boss.approve(await agent.edits(memo, [{ ...linked, at: 'paragraph 1' }])))
    await office.acme.boss.edit(prices, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[12]] }])
    const later = await office.agentFor(office.acme.boss)
    await later.reads(memo)
    const ends = await later.edits(memo, [{ edit: 'removeLink', at: 'paragraph 1', oldIsFine: true }])
    expect((await page(ends)).shows).toMatchObject({ items: [{ name: saying('paragraph 1'), detail: saying('20') }] })
  }, 170_000)
  it('S19 keeps in the history that a person let an old number stand while working in the open file', async () => {
    const { acme, its } = office
    const answer = await fetch(`${its.origin}/v1/files/${prices}/snapshot`, { headers: acme.boss.shows }),
      person = goesLive(its.office, acme.boss, prices),
      { revision } = await person.next('welcome')
    const copy = new LocalCopy(sheet, new Uint8Array(await answer.arrayBuffer()), revision),
      nothing = (): undefined => undefined
    const made = copy.edit(
      [copies('M1')],
      {
        ids: { next: () => randomUUID().replaceAll('-', '') },
        author: 'me',
        authorName: 'boss',
        now: new Date().toISOString(),
        linked: nothing,
        upload: nothing,
      },
      acme.boss.changeId(),
      'Copied',
    )
    if ('refusal' in made) throw new Error(made.refusal.message)
    person.say({
      kind: 'change',
      turn: made.turn,
      baseRevision: revision,
      changeId: made.changeId,
      edits: made.recorded.edits,
      says: made.says,
    })
    await person.next('changed')
    person.leave()
    expect(await newest(prices)).toMatchObject({
      by: 'boss',
      says: 'Copied; old numbers that boss let stand: Sheet1!B1, Sheet1!B2',
    })
  }, 170_000)
})
