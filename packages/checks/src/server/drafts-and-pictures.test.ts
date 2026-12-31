import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { anyText, good, idIn, joins, listIn, saying } from './test-office.ts'
import { agentsOffice, model, slide, type AgentsOffice, type WorkingAgent } from './working-agent.ts'

const textIn = (bytes: Uint8Array): string => new TextDecoder().decode(bytes),
  Shown = giving({ place: Schema.String, picture: Schema.String })
describe('a draft that a person can see, and several pictures at once', () => {
  let office: AgentsOffice, agent: WorkingAgent, sheet: string, draft: string
  beforeAll(async () => {
    office = await agentsOffice()
    agent = await office.agentFor(office.acme.boss)
    sheet = await agent.makes('spreadsheet', 'Model', model, { in: office.acme.shared })
    draft = idIn(
      await agent.edits(sheet, [{ edit: 'setCells', at: 'Sheet1!B5', values: [[99]] }], { draft: 'new' }),
      'draft',
    )
  }, 100_000)
  afterAll(async () => {
    await office.close()
  })

  it('T07 says how a draft is read when its own ID is asked for, and only to who may open it', async () => {
    const stranger = await office.agentFor(await joins(office.its.office, office.acme, 'eve'))
    for (const name of ['fetch', 'open', 'download'] as const) {
      const input = { id: draft, ...(name === 'download' ? { format: 'csv' } : {}) }
      expect(await agent.tries(name, input)).toMatchObject({
        refused: 'invalid',
        message: `This is a draft. Name its file too: {"id":"${sheet}","draft":"${draft}"} is "Model"`,
      })
      expect(await stranger.tries(name, input)).toMatchObject({ refused: 'not_found' })
    }
  }, 60_000)
  it('T07 F11 opens and downloads a draft, says that it is one, and leaves the file as it was', async () => {
    expect(await agent.does('open', { id: sheet, draft })).toMatchObject({
      url: saying(`/review/${sheet}?draft=${draft}`),
      draft,
    })
    const reply = await agent.does('download', { id: sheet, draft, format: 'csv', place: 'Sheet1' }),
      sent = await globalThis.fetch(idIn(reply, 'url'))
    expect(reply).toMatchObject({ draft, revision: 1 })
    expect(sent.headers.get('content-disposition')).toContain('Model (draft).csv')
    expect(textIn(new Uint8Array(await sent.arrayBuffer()))).toMatch(/Net debt,99/)
    expect(
      textIn(await agent.bytesOf(await agent.does('download', { id: sheet, format: 'csv', place: 'Sheet1' }))),
    ).toMatch(/Net debt,142/)
  }, 60_000)
  it('P01 gives a draft to nobody who may not see it', async () => {
    const viewer = await office.agentFor(await joins(office.its.office, office.acme, 'ben', 'viewer'))
    for (const [name, more] of [
      ['open', {}],
      ['download', { format: 'office' }],
    ] as const)
      expect(await viewer.tries(name, { id: sheet, draft, ...more })).toMatchObject({ refused: 'not_found' })
  }, 60_000)
  it('T04 L04 shows several places in one call, each with its name, and reads a file once for them', async () => {
    const deck = await agent.makes('deck', 'Deck', [
      ...slide(sheet),
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Second' },
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Third' },
    ])
    const shown = listIn(
      await agent.does('fetch', { id: deck, what: 'picture', places: ['Slide 1', 'Slide 3'] }),
      'pictures',
      Shown,
    )
    expect(shown.map((p) => p.place)).toEqual(['Slide 1', 'Slide 3'])
    expect(new Set(shown.map((p) => p.picture)).size).toBe(2)
    expect(good(await agent.tries('fetch', { id: deck, what: 'picture', place: 'Slide 2' }))).toMatchObject({
      picture: anyText(),
    })
  }, 100_000)
  it('T04 refuses several places where it would read only the first', async () => {
    for (const what of ['content', 'object', 'outline'])
      expect(await agent.tries('fetch', { id: sheet, what, places: ['Sheet1!A1', 'Sheet1!B5'] })).toMatchObject({
        refused: 'invalid',
        message: saying('each place'),
      })
  }, 60_000)
  it('F11 says how a file on a computer gets here, when somebody names it by its path', async () => {
    expect(await agent.tries('create', { type: 'spreadsheet', title: 'Sales', from: 'in/sales.xlsx' })).toMatchObject({
      refused: 'invalid',
      message: saying('upload'),
    })
    expect(await agent.tries('create', { type: 'spreadsheet', title: 'Sales', from: 'up_nothing' })).toMatchObject({
      refused: 'not_found',
    })
  }, 60_000)
})
