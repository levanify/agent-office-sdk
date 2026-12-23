import { expect, it } from 'vitest'
import { given, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, numberIn } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('S10 N05 A07 navigates the active name scope used by a saved function and removes a local override once [cap:SH-36] [cap:SH-37]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet setCells': '2026-12-20',
        'edit spreadsheet setName': '2026-12-20',
        'edit spreadsheet deleteName': '2026-12-20',
      },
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
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Shared model', in: acme.shared }))
    for (const client of [http, mcp]) {
      for (const name of ['setCells', 'setName', 'deleteName'])
        expect(await client.do('fetch', { id, what: 'capabilities', place: name })).toMatchObject({
          operations: [{ name, permission: 'allowed' }],
        })
    }
    await http.edit(id, [
      { edit: 'addSheet', name: 'East' },
      { edit: 'setCells', at: 'Sheet1!B2', values: [[5]] },
      { edit: 'setCells', at: 'East!C2', values: [[7]] },
    ])
    const local = { edit: 'setName', name: 'QuoteBasis', sheet: 'East', means: 'East!$C$2' }
    await mcp.edit(id, [
      { edit: 'setName', name: 'QuoteBasis', means: 'Sheet1!$B$2' },
      { edit: 'setName', name: 'AddFee', means: '=LAMBDA(n,fee,n+fee)' },
      local,
      { ...local, name: 'QuoteLocal', means: '=100' },
    ])
    const calculations = [
      [
        '=LET(fee,QuoteBasis,MAP(A3:A4,LAMBDA(n,AddFee(n,fee))))',
        '=REDUCE(0,D3#,LAMBDA(a,b,a+b))',
        '=SCAN(0,D3#,LAMBDA(a,b,a+b))',
      ],
    ]
    for (const sheet of ['Sheet1', 'East']) {
      await mcp.edit(id, [
        { edit: 'setCells', at: sheet + '!A3', values: [[10], [20]] },
        { edit: 'setCells', at: sheet + '!D3', values: calculations },
      ])
    }
    const east = 'East!D3:F4',
      home = 'Sheet1!D3:F4'
    const globalValues = [
        [15, 40, 15],
        [25, null, 40],
      ],
      localValues = [
        [17, 44, 17],
        [27, null, 44],
      ]
    expect(await cellsOf(http, id, home)).toEqual(globalValues)
    expect(await cellsOf(mcp, id, east)).toEqual(localValues)
    const { page, problems } = await site.as(boss, '/files/' + id + '?place=Sheet1!A1')
    await page.getByRole('grid').waitFor()
    await saved(page)
    const destination = async () => [
      await page.getByRole('tab', { selected: true }).innerText(),
      await page.getByRole('gridcell', { selected: true }).innerText(),
    ]
    await toCell(page, 'quotebasis')
    expect(await page.getByRole('tab', { selected: true }).innerText()).toBe('Sheet1')
    await until(destination, ['Sheet1', '5'], 10)
    const dropdown = page.getByRole('button', { name: 'Names in this file', exact: true })
    await dropdown.click()
    const menu = page.getByRole('menu', { name: 'Names in this file' })
    expect(await menu.getByRole('menuitem', { name: /^Quote/ }).allInnerTexts()).toEqual(['QuoteBasis'])
    await page.keyboard.press('Escape')
    await toCell(page, 'A1')
    await page.keyboard.type('=')
    await page.getByRole('textbox', { name: 'Cell A1', exact: true }).waitFor({ timeout: 8000 })
    await page.keyboard.insertText('Quot')
    const list = page.getByRole('listbox', { name: 'Functions and names' })
    await list.waitFor({ timeout: 8000 })
    expect(await list.getByRole('option').locator('b').allInnerTexts()).toEqual(['QUOTIENT', 'QuoteBasis'])
    await page.keyboard.press('Escape')
    await page.keyboard.press('Escape')
    await page.getByRole('tab', { name: 'East', exact: true }).click()
    await toCell(page, 'QuoteBasis')
    await until(destination, ['East', '7'], 10)
    await page.getByRole('button', { name: 'Formulas', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^Names/ }).click({ timeout: 8000 })
    await page.getByRole('button', { name: /^QuoteBasis .*B\$2/ }).click({ timeout: 8000 })
    await until(destination, ['Sheet1', '5'], 10)
    const remove = { edit: 'deleteName', sheet: 'East', name: 'QuoteBasis' }
    expect(await viewer.tryEdit(id, [remove])).toHaveProperty('refused', 'not_allowed')
    expect(await stranger.send('fetch', { id, what: 'content', place: east })).toHaveProperty('refused', 'not_found')
    expect(await http.tryEdit(id, [{ ...local, onConflict: 'refuse' }])).toHaveProperty('refused', 'name_taken')
    const seen = await mcp.read(id, { place: east })
    const request = {
      id,
      request: idIn(seen, 'request'),
      seen: [idIn(seen, 'seen')],
      baseRevision: numberIn(seen),
      changeId: mcp.changeId(),
      edits: [remove],
    }
    const [one, replay] = await Promise.all([mcp.do('edit', request), http.do('edit', request)])
    expect(replay).toMatchObject({ change: idIn(one, 'change'), revision: numberIn(seen) + 1 })
    expect(await cellsOf(viewer, id, east)).toEqual(globalValues)
    const undo = await http.do('undo', { of: [idIn(one, 'change')] })
    expect(await cellsOf(mcp, id, east)).toEqual(localValues)
    const copy = await importCopy(boss, id, 'xlsx', await given(http, id), acme.shared)
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    expect(await cellsOf(http, id, east)).toEqual(globalValues)
    expect(await cellsOf(mcp, copy, east)).toEqual(localValues)
    await http.edit(copy, [{ edit: 'setCells', at: 'East!C2', values: [[5]] }])
    expect(await cellsOf(mcp, copy, east)).toEqual(globalValues)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
