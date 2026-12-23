import { expect, it } from 'vitest'
import { given, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, numberIn } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('L05 A07 adds a shared watch in Trace and removes it once across HTTP and MCP [cap:SH-46] [cap:CMD-SPREADSHEET-SET-CELL-WATCH]', async () => {
  const site = await Site.open({
    announced: {
      announced: { 'edit spreadsheet setCells': '2026-12-20', 'edit spreadsheet setCellWatch': '2026-12-20' },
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
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Watches', in: acme.shared }))

    const place = 'Sheet1!B2'
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A2', values: [[7, '=A2*3']] }])
    const { page, problems } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    await toCell(page, 'B2')
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await button('Formulas').click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^Trace this cell/ }).click({ timeout: 8000 })
    await button('Trace the chosen cell').waitFor({ timeout: 8000 })
    expect(await button('Watch B2').count()).toBe(1)
    await button('Watch B2').click()
    await until(() => button('Stop watching B2').count(), 1, 10)
    await saved(page)
    const cell = { value: 21, watched: true }
    for (const client of [http, mcp, viewer]) {
      expect(await client.read(id, { place })).toMatchObject({ cells: [[cell]] })
      expect(await client.read(id, { what: 'object', place })).toMatchObject({ objects: [{ cell }] })
      expect((await client.read(id, { what: 'outline' }))['outline']).toContainEqual({ place, title: 'Watched cell' })
    }
    const change = { edit: 'setCellWatch', cell: place, watched: false }
    for (const client of [http, mcp]) {
      expect(await client.do('fetch', { id, what: 'capabilities', place: 'setCellWatch' })).toMatchObject({
        operations: [{ name: 'setCellWatch', permission: 'allowed' }],
      })
      expect(await client.tryEdit(id, [{ ...change, watched: true }])).toHaveProperty('refused', 'nothing_to_change')
    }
    expect(await viewer.tryEdit(id, [change])).toHaveProperty('refused', 'not_allowed')
    expect(await stranger.send('fetch', { id, what: 'outline' })).toHaveProperty('refused', 'not_found')
    await toCell(page, 'A1')
    await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!A2', values: [[5]] }])
    const target = button('Sheet1!B2 15')
    await until(() => target.count(), 1, 10)
    await target.click()
    await until(() => button('Stop watching B2').count(), 1, 10)
    const copy = await importCopy(boss, id, 'xlsx', await given(http, id), acme.shared)
    expect(await mcp.read(copy, { place })).toMatchObject({ cells: [[{ watched: true, value: 15 }]] })
    const seen = await http.read(id, { place })
    const request = {
      id,
      request: idIn(seen, 'request'),
      seen: [idIn(seen, 'seen')],
      baseRevision: numberIn(seen),
      changeId: mcp.changeId(),
      edits: [change],
    }
    const [one, replay] = await Promise.all([http.do('edit', request), mcp.do('edit', request)])
    expect(replay).toMatchObject({ change: idIn(one, 'change'), revision: numberIn(seen) + 1 })
    await until(() => button('Watch B2').count(), 1, 10)
    const undo = await http.do('undo', { of: [idIn(one, 'change')] })
    await until(() => button('Stop watching B2').count(), 1, 10)
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    await until(() => button('Watch B2').count(), 1, 10)
    expect(await cellsOf(viewer, id, place)).toEqual([[15]])
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
