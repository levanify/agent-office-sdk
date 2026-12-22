import { expect, it } from 'vitest'
import { given, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, numberIn } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('N05 A07 enters a conditional date and reverse payment lookup and replays a shared key change once [cap:SH-32] [cap:SH-33]', async () => {
  const site = await Site.open({ announced: { announced: { 'edit spreadsheet setCells': '2026-12-20' }, able: {} } })
  try {
    const acme = await site.found(),
      boss = acme.boss,
      agent = await agentOf(boss)
    const http = overHttp(agent, site.address).caller,
      mcp = overMcp(agent, site.address)
    const viewer = overMcp(await agentOf(await joins(site.office, acme, 'reader', 'viewer')), site.address)
    const stranger = overHttp(await agentOf((await company(site.office, 'foreign')).boss), site.address).caller
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Payments', in: acme.shared }))
    const at = 'Sheet1!D1',
      place = 'Sheet1!D1:F1'
    const action = { edit: 'setCells', at, values: [[3]] }
    for (const client of [http, mcp]) {
      expect(await client.do('fetch', { id, what: 'capabilities', place: 'setCells' })).toMatchObject({
        operations: [{ name: 'setCells', permission: 'allowed' }],
      })
    }
    await mcp.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [1, 10],
          [2, 20],
          [2, 25],
          [4, 40],
        ],
      },
      { ...action, values: [[2]] },
    ])
    const { page, problems } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    const enter = async (cell: string, formula: string) => {
      await toCell(page, cell)
      await page.keyboard.type('=')
      const field = page.getByRole('textbox', { name: 'Cell ' + cell, exact: true })
      await field.waitFor({ timeout: 8000 })
      await page.keyboard.insertText(formula)
      expect(await field.inputValue()).toBe('=' + formula)
      await page.keyboard.press('Enter')
    }
    const date = 'IF(D1=2,TEXT(DATE(2024,3,0),"yyyy-mm-dd"),TEXT(1234.5,"#,##0.00"))'
    const payment = 'XLOOKUP(D1,A1:A4,B1:B4,"missing",0,-1)'
    const initial = [[2, '2024-02-29', 25]],
      changed = [[3, '1,234.50', 'missing']]
    await enter('E1', date)
    await until(() => cellsOf(http, id, 'Sheet1!E1'), [['2024-02-29']], 10)
    await enter('F1', payment)
    await until(() => cellsOf(mcp, id, place), initial, 10)
    expect(await viewer.tryEdit(id, [action])).toHaveProperty('refused', 'not_allowed')
    expect(await stranger.send('fetch', { id, what: 'content', place })).toHaveProperty('refused', 'not_found')
    expect(await http.tryEdit(id, [{ ...action, at: 'Sheet1!A0' }])).toHaveProperty('refused', 'invalid')
    const seen = await mcp.read(id, { place })
    expect(seen).toMatchObject({
      cells: [[{ value: 2 }, { formula: '=' + date, value: '2024-02-29' }, { formula: '=' + payment, value: 25 }]],
    })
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
    expect(await cellsOf(viewer, id, place)).toEqual(changed)
    const copy = await importCopy(boss, id, 'xlsx', await given(http, id), acme.shared)
    const undo = await http.do('undo', { of: [idIn(one, 'change')] })
    expect(await cellsOf(mcp, id, place)).toEqual(initial)
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    expect(await cellsOf(http, id, place)).toEqual(changed)
    expect(await cellsOf(mcp, copy, place)).toEqual(changed)
    await http.edit(copy, [{ ...action, values: [[2]] }])
    expect(await cellsOf(mcp, copy, place)).toEqual(initial)
    expect(await cellsOf(mcp, id, place)).toEqual(changed)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
