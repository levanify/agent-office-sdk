import { expect, it } from 'vitest'
import { given, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, numberIn } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('N12 A07 names a blocked array in the sheet check and updates its references through a retried edit [cap:SH-34] [cap:SH-38] [cap:SH-39]', async () => {
  const site = await Site.open({
    announced: {
      announced: { 'edit spreadsheet setCells': '2026-12-20', 'edit spreadsheet clearCells': '2026-12-20' },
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
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Customers', in: acme.shared }))
    const place = 'Sheet1!C1',
      range = 'Sheet1!C1:E3'
    const rows = { edit: 'setCells', at: 'Sheet1!A5', values: [[3]] }
    const formula = '=SORT(UNIQUE(FILTER(A1:A5,A1:A5>1)))'
    for (const client of [http, mcp]) {
      for (const name of ['setCells', 'clearCells'])
        expect(await client.do('fetch', { id, what: 'capabilities', place: name })).toMatchObject({
          operations: [{ name, permission: 'allowed' }],
        })
    }
    await mcp.edit(id, [
      { edit: 'setCells', at: 'Sheet1!A1', values: [[9], [1], [9], [3], [5]] },
      { edit: 'setCells', at: 'Sheet1!C3', values: [['keep']] },
    ])
    await http.edit(id, [{ edit: 'setCells', at: place, values: [[formula, '=ROWS(C1#)', '=SUM(C1#)']] }])
    const { page, problems } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    await page.getByRole('button', { name: 'Formulas', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^Check the sheet/ }).click({ timeout: 8000 })
    await page.getByRole('button', { name: 'Check Sheet1', exact: true }).click({ timeout: 8000 })
    await page.getByRole('button', { name: 'Check again', exact: true }).waitFor({ timeout: 8000 })
    const blocked = page.getByText('#SPILL! blocked by C3', { exact: true })
    expect(await blocked.count()).toBe(1)
    const cell = { formula, error: '#SPILL!', spillBlocker: 'C3' }
    for (const client of [http, mcp, viewer]) {
      expect(await client.read(id, { place })).toMatchObject({ cells: [[cell]] })
      expect(await client.read(id, { what: 'object', place })).toMatchObject({ objects: [{ cell }] })
    }
    expect(await stranger.send('fetch', { id, what: 'object', place })).toHaveProperty('refused', 'not_found')
    expect(await viewer.tryEdit(id, [{ edit: 'clearCells', range: 'Sheet1!C3' }])).toHaveProperty(
      'refused',
      'not_allowed',
    )
    expect(await http.tryEdit(id, [{ edit: 'clearCells', range: 'Sheet1!C0' }])).toHaveProperty('refused', 'invalid')
    expect(await cellsOf(mcp, id, 'Sheet1!C3')).toEqual([['keep']])
    const copy = await importCopy(boss, id, 'xlsx', await given(http, id), acme.shared)
    expect(await mcp.read(copy, { place })).toMatchObject({ cells: [[cell]] })
    await toCell(page, 'C3')
    await page.keyboard.press('Delete')
    const full = [
        [3, 3, 17],
        [5, null, null],
        [9, null, null],
      ],
      small = [
        [3, 2, 12],
        [9, null, null],
        [null, null, null],
      ]
    await until(() => cellsOf(http, id, range), full, 10)
    await page.getByRole('button', { name: 'Check again', exact: true }).click()
    await until(() => blocked.count(), 0, 10)
    const seen = await mcp.read(id, { place: 'Sheet1!A5' })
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
    expect(await cellsOf(viewer, id, range)).toEqual(small)
    const undo = await http.do('undo', { of: [idIn(one, 'change')] })
    expect(await cellsOf(mcp, id, range)).toEqual(full)
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    expect(await cellsOf(http, id, range)).toEqual(small)
    await http.edit(copy, [{ edit: 'clearCells', range: 'Sheet1!C3' }])
    expect(await cellsOf(mcp, copy, range)).toEqual(full)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
