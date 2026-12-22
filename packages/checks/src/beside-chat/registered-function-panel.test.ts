import { expect, it } from 'vitest'
import { given, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, numberIn } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('N05 S10 A07 registers a typed function in Names and verifies its dependencies and result through both transports [cap:SH-48]', async () => {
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
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Prices', in: acme.shared }))

    const place = 'Sheet1!C1',
      name = 'AO_Sales_Gross_v1'
    const signature = {
      package: 'Sales',
      version: 1,
      parameters: [
        { name: 'price', type: 'number' },
        { name: 'units', type: 'number' },
      ],
      returns: 'number',
    }
    const means = '=ROUND(price*units,2)',
      registration = { edit: 'setName', means, name, signature }
    const registeredFunction = {
      ...signature,
      functions: ['ROUND'],
      limits: { parameters: 8, characters: 512, tokens: 128 },
    }
    const { page, problems } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await button('Formulas').click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^Names/ }).click({ timeout: 8000 })
    await button('Register function').click({ timeout: 8000 })
    const fill = (field: string, value: string) =>
      page.getByRole('textbox', { name: field, exact: true }).fill(value, { timeout: 8000 })
    await fill('Package', 'Sales')
    await fill('Function name', 'Gross')
    await fill('Parameters', 'price number, units number')
    await fill('Expression', means)
    await button('Register').click({ timeout: 8000 })
    await until(
      async () => JSON.stringify((await http.read(id, { what: 'outline' }))['outline']).includes(name),
      true,
      10,
    )
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[7.25, 3, '=AO_Sales_Gross_v1(A1,B1)']] }])
    await until(() => cellsOf(http, id, place), [[21.75]], 10)
    await saved(page)
    expect(await page.getByText('Uses ROUND', { exact: true }).count()).toBe(1)
    expect(await page.getByText('price number, units number → number', { exact: true }).count()).toBe(1)
    await toCell(page, 'C1')
    await until(() => page.getByRole('gridcell', { selected: true }).innerText({ timeout: 8000 }), '21.75', 10)
    for (const client of [http, mcp, viewer]) {
      const reply = await client.read(id, { what: 'outline' })
      expect(reply['outline']).toContainEqual(expect.objectContaining({ place: name, registeredFunction }))
      expect(new TextEncoder().encode(JSON.stringify(reply)).length).toBeLessThan(4096)
      expect(await cellsOf(client, id, place)).toEqual([[21.75]])
      const details = await client.do('fetch', { id, what: 'capabilities', place: 'setName' })
      expect(details).toMatchObject({
        operations: [
          {
            permission: client === viewer ? 'denied' : 'allowed',
            schema: {
              properties: {
                signature: {
                  properties: {
                    parameters: { maxItems: 8, minItems: 1 },
                    returns: { enum: ['number', 'text', 'boolean'] },
                  },
                },
              },
            },
          },
        ],
      })
    }
    expect(await stranger.send('fetch', { id, what: 'outline' })).toHaveProperty('refused', 'not_found')
    expect(await viewer.tryEdit(id, [registration])).toHaveProperty('refused', 'not_allowed')
    expect(await mcp.tryEdit(id, [registration])).toHaveProperty('refused', 'name_taken')
    const copy = await importCopy(boss, id, 'xlsx', await given(http, id), acme.shared)
    const reopened = await mcp.read(copy, { what: 'outline' })
    expect(reopened['outline']).toContainEqual(expect.objectContaining({ place: name, registeredFunction }))
    await mcp.edit(copy, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[4]] }])
    expect(await cellsOf(http, copy, place)).toEqual([[29]])
    const change = { edit: 'deleteName', name }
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

    expect(await mcp.read(id, { place })).toMatchObject({ cells: [[{ error: '#NAME?' }]] })
    const undo = await http.do('undo', { of: [idIn(one, 'change')] })
    expect(await cellsOf(mcp, id, place)).toEqual([[21.75]])
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    expect(await http.read(id, { place })).toMatchObject({ cells: [[{ error: '#NAME?' }]] })
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
