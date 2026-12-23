import { expect, it } from 'vitest'
import { given, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, numberIn } from '../server/test-office.ts'
import { cellsOf, saved, until } from './hands.ts'
import { Site } from './site.ts'

it('S10 N05 A07 maps a source function once, requires explicit replacement and preserves its calls after XLSX import [cap:SH-44]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet setName': '2026-12-20',
        'edit spreadsheet setCells': '2026-12-20',
        'edit spreadsheet addSheet': '2026-12-20',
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
    const make = async (title: string) => idIn(await http.do('create', { type: 'spreadsheet', title, in: acme.shared }))
    const source = await make('LibraryCost'),
      id = await make('Delivery')
    const name = 'DeliveryCost',
      place = 'Sheet1!C2'
    const means = '=LAMBDA(n,n+Rates!$B$2)',
      sample = { edit: 'setName', name, means, onConflict: 'refuse' }
    await http.edit(source, [{ edit: 'addSheet', name: 'Rates' }, sample])
    await mcp.edit(id, [
      { ...sample, means: '=LAMBDA(n,n-2)' },
      { edit: 'setCells', at: 'Sheet1!B2', values: [[12, '=DeliveryCost(4)']] },
    ])
    expect(await cellsOf(http, id, place)).toEqual([[2]])
    const { page, problems } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await button('Formulas').click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^Names/ }).click({ timeout: 8000 })
    await button('Name the chosen cells').waitFor({ timeout: 8000 })
    expect(await button('Import function').count()).toBe(1)
    await button('Import function').click()
    await page.getByLabel('Find a spreadsheet').fill('LibraryCost')
    await button('Find').click()
    await until(
      () => page.getByRole('combobox', { name: 'Spreadsheet', exact: true }).inputValue({ timeout: 8000 }),
      source,
      10,
    )
    await button('Load functions').click()
    const map = page.getByRole('combobox', { name: 'Map Rates to', exact: true }),
      save = button('Use function')
    await map.waitFor({ timeout: 8000 })
    expect(await save.isDisabled()).toBe(true)
    await map.selectOption({ label: 'Sheet1' })
    expect(await save.isDisabled()).toBe(true)
    await page.getByRole('checkbox', { name: 'Replace DeliveryCost' }).check({ timeout: 8000 })
    await save.click({ timeout: 8000 })
    await until(() => cellsOf(http, id, place), [[16]], 10)
    const exported = { name, parameters: ['n'], parts: ['LAMBDA(n,n+', { sheet: 'Rates', address: '$B$2' }, ')'] }
    for (const client of [http, mcp, viewer]) {
      const reply = await client.read(source, { what: 'outline' })
      expect(reply['outline']).toContainEqual(expect.objectContaining({ place: name, namedFunction: exported }))
    }
    expect(await stranger.send('fetch', { id: source, what: 'outline' })).toHaveProperty('refused', 'not_found')
    const mapped = { ...sample, means: '=LAMBDA(n,n+Sheet1!$B$2)' }
    expect(await viewer.tryEdit(id, [mapped])).toHaveProperty('refused', 'not_allowed')
    for (const client of [http, mcp]) {
      expect(await client.do('fetch', { id, what: 'capabilities', place: 'setName' })).toMatchObject({
        operations: [{ name: 'setName', permission: 'allowed' }],
      })
      expect(await client.tryEdit(id, [mapped])).toHaveProperty('refused', 'name_taken')
    }
    const copy = await importCopy(boss, id, 'xlsx', await given(http, id), acme.shared)
    await mcp.edit(copy, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[5]] }])
    expect(await cellsOf(http, copy, place)).toEqual([[9]])
    const seen = await mcp.read(id, { what: 'outline' })
    const request = {
      id,
      request: idIn(seen, 'request'),
      seen: [idIn(seen, 'seen')],
      baseRevision: numberIn(seen),
      changeId: mcp.changeId(),
      edits: [{ ...mapped, means: '=LAMBDA(n,n*Sheet1!$B$2)', onConflict: 'replace' }],
    }
    const [one, replay] = await Promise.all([http.do('edit', request), mcp.do('edit', request)])
    expect(replay).toMatchObject({ change: idIn(one, 'change'), revision: numberIn(seen) + 1 })
    expect(await cellsOf(viewer, id, place)).toEqual([[48]])
    const undo = await http.do('undo', { of: [idIn(one, 'change')] })
    expect(await cellsOf(mcp, id, place)).toEqual([[16]])
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    expect(await cellsOf(http, id, place)).toEqual([[48]])
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
