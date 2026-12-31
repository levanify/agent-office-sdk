import { readFile } from 'node:fs/promises'
import { gunzipSync } from 'node:zlib'
import { loadFonts } from '@office/draw'
import { decks, documents, picturePainter, spreadsheets, type Office, type Reply } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import {
  agentOf,
  company,
  holding,
  idIn,
  joins,
  makePlace,
  numberIn,
  openOffice,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url)
const View = giving({
  place: Schema.String,
  drawing: Schema.String,
  turns: giving({}),
  about: Schema.optional(Schema.String),
  further: Schema.optional(giving({})),
})
const Grid = giving({
  ...View.schema.fields,
  grid: giving({
    sheet: Schema.String,
    cells: Schema.Array(giving({ at: Schema.String, shown: Schema.String })),
    rows: Schema.Array(giving({ name: Schema.String })),
  }),
})
const Spots = giving({
  ...View.schema.fields,
  spots: Schema.Array(giving({ id: Schema.String, place: Schema.String, text: Schema.String })),
})
const drawn = (view: typeof View.Type): string => gunzipSync(Buffer.from(view.drawing, 'base64')).toString()
const hostile = '<script>alert(1)</script><img src=x onerror=alert(2)>]]>&"'

describe('what our view inside a chat gets', () => {
  let place: Place, office: Office, acme: Company, agent: Caller
  beforeAll(async () => {
    place = await makePlace()
    const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
    office = openOffice(place, {
      types: [decks(fonts), documents(fonts), spreadsheets(fonts)],
      painter: await picturePainter(fontFolder),
    })
    acme = await company(office, 'acme')
    agent = await agentOf(acme.boss)
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })

  const made = async (
    type: string,
    title: string,
    edits: readonly Readonly<Record<string, unknown>>[],
  ): Promise<string> => {
    const id = idIn(await acme.boss.do('create', { type, title, in: acme.shared }))
    await acme.boss.edit(id, edits)
    return id
  }
  const budget = (): Promise<string> =>
    made('spreadsheet', hostile, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Revenue', 100],
          ['Costs', -60],
          ['Profit', '=B1+B2'],
          [hostile, null],
        ],
      },
    ])
  const sees = (who: Caller, id: string, more: Readonly<Record<string, unknown>> = {}): Promise<Reply> =>
    who.do('fetch', { id, what: 'view', ...more })

  it('T22 draws the part of a sheet with what stands in its cells, and nothing of it is markup', async () => {
    const reply = await sees(agent, await budget()),
      view = Schema.decodeUnknownSync(Grid)(reply['view'])
    expect(reply['mayEdit']).toBe(true)
    expect(view.grid.cells).toEqual(holding({ at: 'B3', shown: '40', value: 40, formula: '=B1+B2' }))
    expect(view.grid.cells).toEqual(holding({ at: 'A4', shown: hostile }))
    expect(drawn(view)).toMatch(/^<svg /)
    expect(drawn(view)).not.toMatch(/script|onerror|http:\/\/(?!www\.w3\.org)/)
  })
  it('T21 says nothing again while nothing has changed, and shows the new state after a change', async () => {
    const id = await budget(),
      first = await sees(agent, id),
      basis = { request: idIn(first, 'request'), seen: [idIn(first, 'seen')] }
    expect(await sees(agent, id, { ...basis, since: numberIn(first) })).not.toHaveProperty('view')
    await acme.boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[200]] }])
    expect(
      Schema.decodeUnknownSync(Grid)((await sees(agent, id, { ...basis, since: numberIn(first) }))['view']).grid.cells,
    ).toEqual(holding({ at: 'B3', shown: '140' }))
  })
  it('T21 L02 says that a linked number is not current although the file that shows it has not changed', async () => {
    const model = await budget(),
      deck = await made('deck', 'Shows it', [
        { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Profit REV' },
        { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: 'REV' }, artifact: model, address: 'Sheet1!B3' },
      ]),
      first = await sees(agent, deck, { place: 'Slide 1' })
    const again = (): Promise<Reply> =>
      sees(agent, deck, {
        place: 'Slide 1',
        since: numberIn(first),
        request: idIn(first, 'request'),
        seen: [idIn(first, 'seen')],
      })
    expect([first['notCurrent'], (await again())['notCurrent']]).toEqual([undefined, undefined])
    await acme.boss.edit(model, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[200]] }])
    expect(await again()).toMatchObject({
      revision: numberIn(first),
      notCurrent: [{ state: 'changed', lastKnown: '40', now: '140' }],
    })
    await acme.boss.edit(model, [{ edit: 'deleteRows', rows: 'Sheet1!3:3' }])
    const gone = await again()
    expect(gone).toMatchObject({ notCurrent: [{ state: 'gone' }] })
    expect(gone).not.toHaveProperty('view')
    expect(
      Schema.decodeUnknownSync(Spots)((await sees(agent, deck, { place: 'Slide 1' }))['view']).spots[0]?.text,
    ).toBe('Profit [number missing]')
  }, 120_000)
  it('T20 lets nobody change what their role does not allow, and shows them no formulas', async () => {
    const id = await budget(),
      ada = await joins(office, acme, 'ada', 'viewer'),
      reply = await sees(ada, id),
      only = await sees(await agentOf(acme.boss, true), id)
    expect(reply['mayEdit']).toBe(false)
    expect(only['mayEdit']).toBe(false)
    expect(JSON.stringify(Schema.decodeUnknownSync(Grid)(reply['view']).grid)).not.toContain('=B1+B2')
  })
  it('E03 an edit that relies on an old view is refused', async () => {
    const id = await budget(),
      look = await sees(agent, id),
      seen = idIn(look, 'seen')
    await acme.boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[-70]] }])
    const edit = {
      id,
      request: idIn(look, 'request'),
      seen: [seen],
      reliedOn: [seen],
      baseRevision: numberIn(look),
      edits: [{ edit: 'setCells', at: 'Sheet1!B2', values: [[-1]] }],
      changeId: agent.changeId(),
    }
    expect(await agent.send('edit', edit)).toMatchObject({ refused: 'changed_since' })
  })
  it('T23 begins where the request changed something last, and reaches the parts beside it', async () => {
    const id = await budget(),
      done = await agent.edit(id, [{ edit: 'setCells', at: 'Sheet1!D300', values: [['Here']] }]),
      opened = await agent.do('open', { id, request: idIn(done, 'request'), seen: [idIn(done, 'seen')] })
    expect(opened['place']).toBe('Sheet1!D300')
    const view = Schema.decodeUnknownSync(Grid)((await sees(agent, id, { place: 'Sheet1!D300' }))['view'])
    expect(view.about).toBe('D300')
    expect(view.grid.rows.map((r) => r.name)).toContain('300')
    const above = Schema.decodeUnknownSync(Grid)((await sees(agent, id, { place: view.further?.['above'] }))['view'])
    expect(above.grid.rows.map((r) => r.name)).not.toContain('300')
    expect(Number(above.grid.rows.at(-1)?.name)).toBe(Number(view.grid.rows[0]?.name) - 1)
  })
  it('T22 gives the texts of a slide and of a page, each with the place that an edit takes', async () => {
    const deck = await made('deck', 'Board', [
        { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Revenue grew 12%' },
        { edit: 'addSlide', layout: 'Title Only', where: 'end', title: hostile },
      ]),
      slide = Schema.decodeUnknownSync(Spots)((await sees(agent, deck))['view'])
    expect(slide).toMatchObject({ place: 'Slide 1', turns: { number: 1, of: 2, after: 'Slide 2' } })
    const title = slide.spots.find((s) => s.text === 'Revenue grew 12%')
    await agent.edit(deck, [{ edit: 'setText', at: title?.id, text: '14', part: { from: 13, to: 15 } }])
    expect(Schema.decodeUnknownSync(Spots)((await sees(agent, deck))['view']).spots).toEqual(
      holding({ text: 'Revenue grew 14%' }),
    )
    expect(drawn(Schema.decodeUnknownSync(View)((await sees(agent, deck, { place: 'Slide 2' }))['view']))).not.toMatch(
      /script|onerror/,
    )
    const doc = await made('document', 'Memo', [
        {
          edit: 'insertBlocks',
          where: 'end',
          blocks: [{ paragraph: 'Results', named: 'Heading 1' }, { paragraph: 'Costs fell.' }],
        },
      ]),
      page = Schema.decodeUnknownSync(Spots)((await sees(agent, doc))['view']),
      costs = page.spots.find((s) => s.text === 'Costs fell.')
    expect(page).toMatchObject({ place: 'page 1' })
    await agent.edit(doc, [{ edit: 'setText', at: costs?.id, text: 'Costs rose.' }])
    expect(Schema.decodeUnknownSync(Spots)((await sees(agent, doc, { place: costs?.id }))['view'])).toMatchObject({
      about: costs?.id,
    })
  })
  it('V06 counts the question of a view as work of an agent only when something has changed', async () => {
    const paid = openOffice(place, {
        types: [spreadsheets(await loadFonts((file) => readFile(new URL(file, fontFolder))))],
        painter: await picturePainter(fontFolder),
        plans: { trial: { name: 'trial', files: 9, agentWork: 99, requests: 999, days: 14 } },
      }),
      its = await company(paid, 'counted'),
      asks = await agentOf(its.boss)
    const used = async (): Promise<number> =>
        Number(
          (await place.database.ask('select used from agent_work where organisation_id = $1', [its.id]))[0]?.['used'] ??
            0,
        ),
      id = idIn(await its.boss.do('create', { type: 'spreadsheet', title: 'Budget', in: its.shared })),
      before = await used(),
      first = await asks.do('fetch', { id, what: 'view', place: 'Sheet1!A1' })
    expect((await used()) - before).toBe(1)
    for (let i = 0; i < 4; i++)
      expect(
        await asks.do('fetch', { id, what: 'view', place: 'Sheet1!A1', since: numberIn(first) }),
      ).not.toHaveProperty('view')
    expect((await used()) - before).toBe(1)
    await paid.close()
  })
})
