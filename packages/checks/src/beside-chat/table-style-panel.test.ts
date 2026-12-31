import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { given, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, listIn, numberIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('D09 A07 edits one side and a margin in Format before a shared cell override is retried and reopened [cap:SL-31]', async () => {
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
    await range.fill('A2')
    await range.press('Enter')
    await button('Insert rows above').first().waitFor({ timeout: 8000 })
    const border = button('Apply border')
    expect(await border.count()).toBe(1)
    const change = async (label: RegExp, text: string) => {
      const item = page.getByLabel(label)
      await item.fill(text)
      await item.press('Enter')
    }
    const read = { id, what: 'object', place: table + '/A2' }
    const edge = Schema.Struct({
      kind: Schema.String,
      source: Schema.String,
      width: Schema.optional(Schema.Finite),
      colour: Schema.optional(Schema.String),
    })
    const appearance = Schema.Struct({
      margins: Schema.Struct({ left: Schema.Finite }),
      borders: Schema.Struct({ left: Schema.Array(edge), right: Schema.Array(edge) }),
      runs: Schema.Array(Schema.Struct({ text: Schema.String, italic: Schema.Boolean })),
    })
    const inspect = async (cell: string) =>
      listIn(
        await mcp.do('fetch', { ...read, place: table + '/' + cell }),
        'objects',
        Schema.Struct({ tableCell: Schema.Struct({ appearance }) }),
      )[0]?.tableCell.appearance
    await change(/^Left cell margin/, '14')
    await until(async () => (await inspect('A2'))?.margins.left, 14, 10)
    await page.getByLabel(/^Border side/).selectOption('right')
    await change(/^Border width/, '3')
    await page.getByLabel('Border colour', { exact: true }).fill('#bb1122')
    await border.click()
    await until(async () => (await inspect('B2'))?.borders.left[0]?.colour, '#BB1122', 10)
    const saved = await inspect('A2')
    expect(saved?.borders.right).toEqual([{ kind: 'line', width: 3, source: 'cell', colour: '#BB1122' }])
    await button('Remove border').click()
    await until(async () => (await inspect('B2'))?.borders.left[0]?.kind, 'none', 10)
    await border.click()
    await until(async () => inspect('A2'), saved, 10)
    const action = { edit: 'setTableCells', table, cells: 'A2', style: { text: { italic: true } } }
    for (const client of [http, mcp]) {
      for (const name of ['setTableLayout', 'setTableCells'])
        expect(await client.do('fetch', { id, what: 'capabilities', place: name })).toMatchObject({
          operations: [{ name, permission: 'allowed' }],
        })
      expect(await client.do('fetch', { ...read, what: 'content' })).toMatchObject({
        text: [{ tableCell: { appearance: saved } }],
      })
    }
    expect(await viewer.tryEdit(id, [action])).toHaveProperty('refused', 'not_allowed')
    expect(await stranger.send('fetch', read)).toHaveProperty('refused', 'not_found')
    expect(await http.tryEdit(id, [{ ...action, style: { margins: { left: -1 } } }])).toHaveProperty(
      'refused',
      'invalid',
    )
    expect(await inspect('A2')).toEqual(saved)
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
    const edited = await inspect('A2')
    expect(edited).toEqual({ ...saved, runs: [{ text: 'West', italic: true }] })
    const copy = await importCopy(boss, id, 'pptx', await given(http, id), acme.shared)
    const undo = await http.do('undo', { of: [idIn(one, 'change')] })
    expect(await inspect('A2')).toEqual(saved)
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    expect(await inspect('A2')).toEqual(edited)
    expect(await mcp.do('fetch', { ...read, id: copy })).toMatchObject({
      objects: [{ tableCell: { appearance: edited } }],
    })
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
