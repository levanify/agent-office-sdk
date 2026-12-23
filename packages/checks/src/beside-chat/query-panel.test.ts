import { expect, it } from 'vitest'
import { given, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, numberIn } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('N05 S02 A07 groups mixed payments from the editor and replays a row insertion across HTTP and MCP [cap:SH-35] [cap:FN-QUERY]', async () => {
  const site = await Site.open({
    announced: {
      announced: { 'edit spreadsheet setCells': '2026-12-20', 'edit spreadsheet insertRows': '2026-12-20' },
      able: {},
    },
  })
  try {
    const acme = await site.found(),
      boss = acme.boss,
      agent = await agentOf(boss)
    const http = overHttp(agent, site.address).caller,
      mcp = overMcp(agent, site.address)
    const viewer = overMcp(await agentOf(await joins(site.office, acme, 'reader', 'viewer')), site.address)
    const stranger = overHttp(await agentOf((await company(site.office, 'foreign')).boss), site.address).caller
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Grouped receipts', in: acme.shared }))
    const place = 'Sheet1!G1:J3',
      x = 9e307
    const rows = { edit: 'insertRows', before: 'Sheet1!6', values: [['East', -x, true]] }
    const query = 'QUERY(A1:C7,"select A,sum(B),avg(B),count(B) where C = true group by A order by sum(B) desc",1)'
    const header = ['Office', 'sum Payment', 'avg Payment', 'count Payment']
    const west = ['West', 1e307, 1e307, 1]
    const initial = [header, ['East', x, x / 3, 4], west],
      changed = [header, west, ['East', 0, 0, 5]]
    for (const client of [http, mcp]) {
      for (const name of ['setCells', 'insertRows'])
        expect(await client.do('fetch', { id, what: 'capabilities', place: name })).toMatchObject({
          operations: [{ name, permission: 'allowed' }],
        })
    }
    await mcp.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Office', 'Payment', 'Paid'],
          ['East', x, true],
          ['East', x, true],
          ['East', -x, true],
          ['West', 1e307, true],
          ['East', 'pending', true],
          ['West', x, false],
        ],
      },
    ])
    const { page, problems } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    await toCell(page, 'G1')
    await page.keyboard.type('=')
    const field = page.getByRole('textbox', { name: 'Cell G1', exact: true })
    await field.waitFor({ timeout: 8000 })
    await page.keyboard.insertText(query)
    expect(await field.inputValue()).toBe('=' + query)
    await page.keyboard.press('Enter')
    await until(() => cellsOf(http, id, place), initial, 10)
    expect(await viewer.tryEdit(id, [rows])).toHaveProperty('refused', 'not_allowed')
    expect(await stranger.send('fetch', { id, what: 'content', place })).toHaveProperty('refused', 'not_found')
    expect(await http.tryEdit(id, [{ ...rows, before: 'Sheet1!0' }])).toHaveProperty('refused', 'invalid')
    const seen = await mcp.read(id, { place: 'Sheet1!A1:C7' })
    const request = {
      id,
      request: idIn(seen, 'request'),
      seen: [idIn(seen, 'seen')],
      baseRevision: numberIn(seen),
      changeId: mcp.changeId(),
      edits: [rows],
    }
    const [one, replay] = await Promise.all([mcp.do('edit', request), http.do('edit', request)])
    expect(replay).toMatchObject({ change: idIn(one, 'change'), revision: numberIn(seen) + 1 })
    expect(await cellsOf(viewer, id, place)).toEqual(changed)
    const copy = await importCopy(boss, id, 'xlsx', await given(http, id), acme.shared)
    const undo = await http.do('undo', { of: [idIn(one, 'change')] })
    expect(await cellsOf(mcp, id, place)).toEqual(initial)
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    expect(await cellsOf(http, id, place)).toEqual(changed)
    expect(await cellsOf(mcp, copy, place)).toEqual(changed)
    await http.edit(copy, [{ edit: 'setCells', at: 'Sheet1!C6', values: [[false]] }])
    expect(await cellsOf(mcp, copy, place)).toEqual(initial)
    expect(await cellsOf(mcp, id, place)).toEqual(changed)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
