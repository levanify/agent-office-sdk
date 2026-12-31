import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { given, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, listIn, numberIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D09 A07 selects table ranges and preserves a split across remote insertions, retries and PowerPoint copy [cap:SL-29] [cap:SL-30]', async () => {
  const site = await Site.open()
  try {
    const acme = await site.found(),
      boss = acme.boss,
      agent = await agentOf(boss)
    const http = overHttp(agent, site.address).caller,
      mcp = overMcp(agent, site.address)
    const viewer = overMcp(await agentOf(await joins(site.office, acme, 'reader', 'viewer')), site.address)
    const stranger = overHttp(await agentOf((await company(site.office, 'foreign')).boss), site.address).caller

    const id = idIn(await http.do('create', { type: 'deck', title: 'Sales table', in: acme.shared }))
    const table = 'Slide 1/Volumes'
    const content = [
      ['Region', 'Count'],
      ['West', '12'],
      ['North', '20'],
    ]
    await http.edit(id, [
      { edit: 'addSlide', where: 'end', layout: 'Blank' },
      {
        edit: 'addTable',
        slide: 'Slide 1',
        name: 'Volumes',
        position: { x: 50, y: 80, width: 320, height: 150 },
        content,
      },
    ])
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=' + encodeURIComponent(table))
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await page
      .getByRole('button', { name: /^Format \(/ })
      .first()
      .click({ timeout: 12000 })
    await button('All lines').first().waitFor({ timeout: 8000 })
    const range = page.getByLabel('Select cells', { exact: true })
    expect(await range.count()).toBe(1)
    const choose = async (address: string) => {
      await range.fill(address)
      await range.press('Enter')
    }
    const read = { id, what: 'object', place: table }
    const tableGrid = Schema.Struct({
      rows: Schema.Array(Schema.Struct({ id: Schema.String })),
      columns: Schema.Array(Schema.Struct({ id: Schema.String })),
      spans: Schema.Array(Schema.String),
    })
    const grid = async () => listIn(await mcp.do('fetch', read), 'objects', Schema.Struct({ tableGrid }))[0]?.tableGrid
    const inspect = async (cell: string) =>
      listIn(
        await http.do('fetch', { ...read, place: table + '/' + cell }),
        'objects',
        Schema.Struct({
          text: Schema.String,
          tableCell: Schema.Struct({ owner: Schema.String, covered: Schema.Boolean }),
        }),
      )[0]
    const before = await grid()
    await choose('B2')
    await button('Insert rows above').first().click()
    await until(async () => (await grid())?.rows.length, 4, 10)
    await until(async () => range.inputValue(), 'B3', 10)
    await button('Insert columns left').first().click()
    await until(async () => (await grid())?.columns.length, 3, 10)
    await until(async () => range.inputValue(), 'C3', 10)
    await choose('B2')
    await button('Delete rows').first().click()
    await until(async () => (await grid())?.rows.length, 3, 10)
    await choose('B2')
    await button('Delete columns').first().click()
    await until(grid, before, 10)
    await choose('A2:B3')
    await button('Merge or split cells').first().click()
    await until(async () => (await grid())?.spans, ['A2:B3'], 10)
    expect(await inspect('B3')).toMatchObject({ tableCell: { owner: 'A2', covered: true } })
    await choose('A2')
    await button('Merge or split cells').first().click()
    await until(grid, before, 10)
    expect(await inspect('B3')).toMatchObject({ text: '20', tableCell: { owner: 'B3', covered: false } })
    await choose('B3')
    const action = { edit: 'insertTableRows', table, before: 2, content: [['South', '7']] }
    for (const client of [http, mcp]) {
      for (const edit of [
        'insertTableRows',
        'insertTableColumns',
        'deleteTableRows',
        'deleteTableColumns',
        'mergeTableCells',
      ]) {
        expect(await client.do('fetch', { id, what: 'capabilities', place: edit })).toMatchObject({
          operations: [{ name: edit, permission: 'allowed' }],
        })
      }
    }
    expect(await viewer.tryEdit(id, [action])).toHaveProperty('refused', 'not_allowed')
    expect(await stranger.send('fetch', read)).toHaveProperty('refused', 'not_found')
    expect(await http.tryEdit(id, [{ edit: 'mergeTableCells', table, cells: 'A1:D4', merge: true }])).toHaveProperty(
      'refused',
      'invalid',
    )
    expect(await grid()).toEqual(before)
    const seen = await mcp.do('fetch', read)
    const request = {
      id,
      request: idIn(seen, 'request'),
      seen: [idIn(seen, 'seen')],
      baseRevision: numberIn(seen),
      changeId: mcp.changeId(),
      edits: [action],
    }
    const [one, replay] = await Promise.all([mcp.do('edit', request), http.do('edit', request)])
    expect(replay).toMatchObject({ change: idIn(one, 'change'), revision: numberIn(seen) + 1 })
    await until(async () => range.inputValue(), 'B4', 10)
    const edited = await grid()
    expect(edited?.rows).toHaveLength(4)
    expect((await inspect('B4'))?.text).toBe('20')
    const copy = await importCopy(boss, id, 'pptx', await given(http, id), acme.shared)
    const undo = await http.do('undo', { of: [idIn(one, 'change')] })
    expect(await grid()).toEqual(before)
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    expect(await grid()).toEqual(edited)
    expect(await mcp.do('fetch', { ...read, id: copy })).toMatchObject({ objects: [{ tableGrid: edited }] })
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
