import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { inOffice, sent } from './changed-in-office.ts'
import { good, idIn, listIn, matching, saying } from './test-office.ts'
import { agentsOffice, type AgentsOffice, type WorkingAgent } from './working-agent.ts'

const Doubt = giving({
  place: Schema.String,
  state: Schema.String,
  lastKnown: Schema.optional(Schema.Unknown),
  formulaRemoved: Schema.optional(Schema.Boolean),
})
const textIn = (bytes: Uint8Array): string => new TextDecoder().decode(bytes),
  names = Array.from({ length: 12 }, (_, i) => `Sheet1!C${i + 1}`)
describe('downloads that hold something a person has to know', () => {
  let office: AgentsOffice, agent: WorkingAgent, prices: string
  beforeAll(async () => {
    office = await agentsOffice()
    agent = await office.agentFor(office.acme.boss)
    const made = await agent.makes('spreadsheet', 'Made', [
      { edit: 'setCells', at: 'Sheet1!A1', values: [[10, '=A1*2', '=B1+1', '=IFERROR(B1,0)']] },
      { edit: 'setCells', at: 'Sheet1!C2', values: names.slice(1).map((_, i) => [`=$B$1+${i + 2}`]) },
    ])
    const bytes = inOffice(await agent.bytesOf(await agent.does('download', { id: made, format: 'office' })), (text) =>
      text
        .replace('<f>A1*2</f>', '<f>ACMEPRICE("price",A1)</f>')
        .replace('<f>B1+1</f><v>21</v>', '<f>B1+1</f><v>5</v>'),
    )
    prices = await agent.makes('spreadsheet', 'Prices', [], {
      from: await sent(office.acme.boss, 'Prices.xlsx', bytes),
      asNew: true,
      in: office.acme.shared,
    })
    await agent.reads(prices)
    await agent.edits(prices, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[11]] }])
  }, 170_000)
  afterAll(async () => {
    await office.close()
  })

  it('F11 keeps a csv back until a person has seen every old number in it, and gives the list along', async () => {
    const asks = { id: prices, format: 'csv' } as const,
      waits = await agent.does('download', asks)
    expect(waits).toMatchObject({ status: 'waiting_for_approval', approvalUrl: matching(/approve/) })
    for (const field of ['url', 'listUrl']) expect(waits).not.toHaveProperty(field)
    expect(await agent.does('download', asks)).toMatchObject({ status: 'waiting_for_approval' })
    good(await office.acme.boss.approve(waits))
    const ready = await agent.does('download', asks),
      list = textIn(new Uint8Array(await (await fetch(idIn(ready, 'listUrl'))).arrayBuffer()))
    expect(ready).toMatchObject({ status: 'ready', copy: 'full' })
    for (const place of [...names, 'Sheet1!B1', 'Sheet1!D1']) expect(list).toContain(place)
    expect(textIn(await agent.bytesOf(ready))).toContain('(out of date)')
    await agent.edits(prices, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[12]] }])
    expect(await agent.does('download', asks), 'another version').toMatchObject({ status: 'waiting_for_approval' })
  }, 170_000)
  it('F11 gives a csv at once when every number in it is current', async () => {
    const id = await agent.makes('spreadsheet', 'Current', [
      { edit: 'setCells', at: 'Sheet1!A1', values: [[1, '=A1+1']] },
    ])
    const ready = await agent.does('download', { id, format: 'csv' })
    expect(ready).toMatchObject({ status: 'ready', notCurrent: [] })
    expect(ready).not.toHaveProperty('listUrl')
  }, 170_000)
  it('F11 says which formulas an office copy lost, and that old results stand in the file as it was uploaded', async () => {
    const doubts = listIn(await agent.does('download', { id: prices, format: 'office' }), 'notCurrent', Doubt)
    expect(doubts.filter((d) => d.formulaRemoved === true).map((d) => d.place)).toEqual(['Sheet1!D1'])
    expect(doubts.map((d) => d.place)).toEqual(expect.arrayContaining(names))
    const original = await agent.does('download', { id: prices, format: 'original' })
    expect(original).toMatchObject({ notes: [saying('as it was uploaded')] })
    expect(listIn(original, 'notCurrent', Doubt).find((d) => d.place === 'Sheet1!B1')).toMatchObject({
      state: 'may_be_old',
    })
  }, 170_000)
  it('F11 names what a pdf and a picture show only approximately', async () => {
    const id = await agent.makes('deck', 'Fonts', [
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Sales' },
      { edit: 'setTextStyle', at: 'Slide 1/Title 1', style: { font: 'Papyrus' } },
    ])
    for (const format of ['pdf', 'png'] as const)
      expect((await agent.does('download', { id, format }))['notExact'], format).toEqual([saying('Papyrus')])
    expect(await agent.does('download', { id, format: 'office' })).not.toHaveProperty('notExact')
  }, 170_000)
  it('F13 says that a changed office copy of a draft comes back as a new file, and how to change the draft instead', async () => {
    const draft = idIn(
      await agent.edits(prices, [{ edit: 'setCells', at: 'Sheet1!F1', values: [[1]] }], { draft: 'new' }),
      'draft',
    )
    expect(await agent.does('download', { id: prices, draft, format: 'office' })).toMatchObject({
      notes: [saying('merge'), saying('Sheet1!D1')],
    })
    expect(await agent.does('download', { id: prices, format: 'office' })).toMatchObject({
      notes: [saying('Sheet1!D1')],
    })
  }, 170_000)
})
