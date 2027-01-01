import { giving, isRefusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import type { Reply } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { given, inOffice, sendBack, sent } from './changed-in-office.ts'
import { good, idIn, joins, listIn, numberIn, saying, type Caller } from './test-office.ts'
import { agentsOffice, type AgentsOffice, type WorkingAgent } from './working-agent.ts'

const Change = giving({ says: Schema.String, by: Schema.String, revision: Schema.Finite }),
  State = giving({ state: Schema.String, value: Schema.optional(Schema.Unknown) })
const Traced = giving({ place: Schema.String, from: Schema.String }),
  Doubt = giving({ place: Schema.String })
describe('numbers that only an add-in can work out', () => {
  let office: AgentsOffice, agent: WorkingAgent, boss: Caller, uploaded: Uint8Array
  beforeAll(async () => {
    office = await agentsOffice()
    boss = office.acme.boss
    agent = await office.agentFor(boss)
    const made = await agent.makes('spreadsheet', 'Made', [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [10, '=A1*2', '=IFERROR(B1,0)', '=B1+1'],
          [7, '=A2*3'],
        ],
      },
    ])
    uploaded = inOffice(await agent.bytesOf(await agent.does('download', { id: made, format: 'office' })), (text) =>
      text
        .replace('<f>A1*2</f>', '<f>ACMEPRICE("price",A1)</f>')
        .replace('<f>A2*3</f>', '<f>ACMEPRICE("price",A2)</f>'),
    )
  }, 170_000)
  afterAll(async () => {
    await office.close()
  })
  const prices = async (title: string): Promise<string> => {
    agent = await office.agentFor(boss)
    const id = await agent.makes('spreadsheet', title, [], {
      from: await sent(boss, `${title}.xlsx`, uploaded),
      in: office.acme.shared,
      asNew: true,
    })
    await agent.reads(id)
    await agent.edits(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[11]] }])
    return id
  }
  const history = async (id: string): Promise<readonly (typeof Change.Type)[]> =>
    listIn(await boss.do('fetch', { id, what: 'history' }), 'changes', Change)
  const sheetOf = (bytes: Uint8Array): string => OfficePackage.open(bytes).text('xl/worksheets/sheet1.xml') ?? ''
  const stateAt = async (id: string, place: string): Promise<readonly unknown[]> =>
    listIn(await boss.read(id, { place }), 'cells', Schema.Array(State))
      .flat()
      .map((c) => [c.state, c.value])
  const csvOf = async (id: string): Promise<Reply> => boss.do('download', { id, format: 'csv' })

  it('F11 pages the same export, distinguishes dependent warnings and refuses another revision', async () => {
    const id = await prices('Paged warnings'),
      ask = { id, format: 'office', limit: 1 },
      page = await boss.do('download', ask)
    expect(page).toMatchObject({
      warningCount: 3,
      confirmableCount: 1,
      notCurrent: [{ place: 'Sheet1!B1', confirmable: true }],
    })
    const after = idIn(page, 'next'),
      next = await boss.do('download', { ...ask, after })
    expect(next['url']).toBe(page['url'])
    expect(next).toMatchObject({ notCurrent: [{ place: 'Sheet1!C1' }] })
    expect(listIn(next, 'notCurrent', giving({ place: Schema.String }))[0]).not.toHaveProperty('confirmable')
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!G1', values: [[23]] }])
    expect(await boss.send('download', { ...ask, after })).toMatchObject({ refused: 'changed_since' })
    expect(
      await boss.tryEdit(
        id,
        [{ edit: 'confirmResults', reviewed: [{ place: 'Sheet1!B1', value: 20 }], oldIsFine: true }],
        { baseRevision: numberIn(page) },
      ),
    ).toMatchObject({ refused: 'changed_since' })
    expect(await boss.read(id, { place: 'Sheet1!B1' })).toMatchObject({
      cells: [[{ state: 'out_of_date', lastKnown: 20 }]],
    })
  })
  it('F11 gives a person a copy that keeps every formula, says what may be wrong in it, and keeps that in the history', async () => {
    const id = await prices('Refreshed'),
      before = await history(id),
      plain = sheetOf(await given(boss, id)),
      reply = await boss.do('download', { id, format: 'office', toRefresh: true }),
      copy = sheetOf(new Uint8Array(await (await fetch(idIn(reply, 'url'))).arrayBuffer()))
    expect([plain.includes('IFERROR'), copy.includes('IFERROR'), copy.includes('ACMEPRICE(')]).toEqual([
      false,
      true,
      true,
    ])
    expect(reply).toMatchObject({ status: 'ready', copy: 'refresh', notes: [saying('without the add-in')] })
    const [newest, ...rest] = await history(id)
    expect(newest).toMatchObject({ by: 'boss', says: saying('to refresh in Excel') })
    expect(rest).toEqual(before)
    expect(await stateAt(id, 'Sheet1!A1')).toEqual([['typed', 11]])
  }, 170_000)
  it('F13 takes the numbers that the add-in worked out from a copy that was refreshed and sent back', async () => {
    const id = await prices('Returning'),
      reply = await boss.do('download', { id, format: 'office', toRefresh: true }),
      copy = new Uint8Array(await (await fetch(idIn(reply, 'url'))).arrayBuffer())
    const refreshed = inOffice(copy, (text) =>
      text
        .replace(/(<f>ACMEPRICE\("price",A1\)<\/f>)<v>[^<]*<\/v>/, '$1<v>44</v>')
        .replace(/(<c r="B1"[^>]*?) t="e"/, '$1'),
    )
    const back = good(await sendBack(boss, 'xlsx', refreshed))
    expect(back).toMatchObject({ id, existed: true })
    const draft = idIn(back, 'draft')
    good(
      await boss.send('merge', { id, draft, baseRevision: numberIn(await boss.read(id)), changeId: boss.changeId() }),
    )
    expect(await stateAt(id, 'Sheet1!B1')).toEqual([['saved', 44]])
  }, 170_000)
  it('F11 refuses such a copy to an agent, to somebody who may not edit, and of anything but the Excel file as it is now', async () => {
    const id = await prices('Refused'),
      viewer = await joins(office.its.office, office.acme, 'vera', 'viewer'),
      revisions = (await history(id)).length
    const asked = async (who: Caller, more: object): Promise<string> => {
      const reply = await who.send('download', { id, format: 'office', toRefresh: true, ...more })
      return isRefusal(reply) ? reply.refused : 'given'
    }
    const byAgent = await agent.tries('download', { id, format: 'office', toRefresh: true })
    expect(isRefusal(byAgent) ? byAgent.refused : 'given').toBe('not_allowed')
    expect([
      await asked(viewer, {}),
      await asked(boss, { format: 'csv' }),
      await asked(boss, { numbersOnly: true }),
      await asked(boss, { revision: 0 }),
    ]).toEqual(['not_allowed', 'invalid', 'invalid', 'invalid'])
    expect(await history(id)).toHaveLength(revisions)
  }, 170_000)
  it('F11 lets a person say that an old number still holds, and from then on it leaves as a number, with the name and the day', async () => {
    const id = await prices('Holding')
    expect(await csvOf(id)).toMatchObject({ status: 'waiting_for_approval' })
    expect(await stateAt(id, 'Sheet1!B1:B2')).toEqual([
      ['out_of_date', undefined],
      ['saved', 21],
    ])
    expect(await boss.edit(id, [{ edit: 'confirmResults', range: 'Sheet1!B1', oldIsFine: true }])).toMatchObject({
      status: 'done',
    })
    expect(await stateAt(id, 'Sheet1!B1:D1')).toEqual([
      ['saved', 20],
      ['calculated', 20],
      ['calculated', 21],
    ])
    const csv = await csvOf(id),
      text = new TextDecoder().decode(await (await fetch(idIn(csv, 'url'))).arrayBuffer()),
      office_ = await boss.do('download', { id, format: 'office' })
    expect([csv['status'], text.split(/\r?\n/)[0], listIn(office_, 'notCurrent', Doubt)]).toEqual([
      'ready',
      '11,20,20,21',
      [],
    ])
    const traced = listIn(await boss.do('fetch', { id, what: 'trace', place: 'Sheet1!D1' }), 'sources', Traced)
    expect(traced.find((t) => t.place === 'Sheet1!B1' && t.from.includes('still holds'))?.from).toMatch(
      /boss said on \d{4}-\d\d-\d\d/,
    )
    expect((await history(id))[0]).toMatchObject({
      by: 'boss',
      says: saying('old numbers that boss let stand: Sheet1!B1'),
    })
  }, 170_000)
  it('F11 lets a person decide when an agent says that an old number still holds', async () => {
    const id = await prices('Asking')
    const unsaid = await agent.triesEdits(id, [{ edit: 'confirmResults', range: 'Sheet1!B1' }])
    expect(isRefusal(unsaid) ? unsaid.refused : 'done').toBe('unconfirmed')
    const waits = await agent.edits(id, [{ edit: 'confirmResults', range: 'Sheet1!B1', oldIsFine: true }])
    expect(waits).toMatchObject({ status: 'waiting_for_approval' })
    expect(await stateAt(id, 'Sheet1!B1')).toEqual([['out_of_date', undefined]])
    good(await boss.approve(waits))
    expect(await stateAt(id, 'Sheet1!B1')).toEqual([['saved', 20]])
  }, 170_000)
})
