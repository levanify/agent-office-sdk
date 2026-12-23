import { expect, it } from 'vitest'
import { given, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, numberIn } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('N05 L05 A07 steps through a calculation and restarts at the first input after an agent edit [cap:SH-46]', async () => {
  const site = await Site.open({
    announced: {
      announced: { 'edit spreadsheet setCells': '2026-12-20' },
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
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Expressions', in: acme.shared }))

    const place = 'Sheet1!B2'
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A2', values: [[7, '=A2*3+2', '=SUM(A2:B2)']] }])
    const { page, problems } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    await toCell(page, 'B2')
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    await button('Formulas').click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^Trace this cell/ }).click({ timeout: 8000 })
    await button('Trace the chosen cell').waitFor({ timeout: 8000 })

    await button('Trace the chosen cell').click({ timeout: 8000 })
    const words = (text: string) => page.getByText(text, { exact: true })
    await words('It uses').waitFor({ timeout: 8000 })
    expect(await words('Step 1 of 3').count()).toBe(1)
    expect(await words('Sheet1!A2 = 7').count()).toBe(1)
    const previous = button('Previous step'),
      next = button('Next step')
    expect(await previous.isDisabled()).toBe(true)
    await next.click()
    expect(await words('7 * 3 = 21').count()).toBe(1)
    await next.click()
    expect(await words('21 + 2 = 23').count()).toBe(1)
    expect(await next.isDisabled()).toBe(true)
    await previous.click()
    expect(await words('Step 2 of 3').count()).toBe(1)
    const inspect = { what: 'object', place }
    const explanation = (n: number) => ({
      state: 'complete',
      steps: [
        { operation: 'read', at: 'Sheet1!A2', result: n },
        { operation: '*', left: n, right: 3, result: n * 3 },
        { operation: '+', left: n * 3, right: 2, result: n * 3 + 2 },
      ],
    })
    const before = numberIn(await http.read(id, inspect))
    for (const client of [http, mcp, viewer]) {
      const seen = await client.read(id, inspect)
      expect(seen).toMatchObject({ revision: before, objects: [{ cell: { value: 23, evaluation: explanation(7) } }] })
      expect(new TextEncoder().encode(JSON.stringify(seen)).length).toBeLessThan(4096)
      const range = await client.read(id, { what: 'object', place: 'Sheet1!B2:C2' })
      expect(JSON.stringify(range)).not.toContain('"evaluation"')
      expect(await client.read(id, { what: 'object', place: 'Sheet1!C2' })).toMatchObject({
        objects: [{ cell: { evaluation: { state: 'unavailable', reason: 'unsupported' } } }],
      })
    }
    expect(await stranger.send('fetch', { id, ...inspect })).toHaveProperty('refused', 'not_found')
    const update = { edit: 'setCells', at: 'Sheet1!A2', values: [[5]] }
    expect(await viewer.tryEdit(id, [update])).toHaveProperty('refused', 'not_allowed')
    const changed = await mcp.edit(id, [update])
    await until(() => words('Sheet1!A2 = 5').count(), 1, 10)
    expect(await words('Step 1 of 3').count()).toBe(1)
    expect(await http.read(id, inspect)).toMatchObject({
      revision: before + 1,
      objects: [{ cell: { value: 17, evaluation: explanation(5) } }],
    })
    const copy = await importCopy(boss, id, 'xlsx', await given(http, id), acme.shared)
    await http.edit(copy, [{ ...update, values: [[2]] }])
    expect(await mcp.read(copy, inspect)).toMatchObject({
      objects: [{ cell: { value: 8, evaluation: explanation(2) } }],
    })
    await http.do('undo', { of: [idIn(changed, 'change')] })
    await until(() => words('Sheet1!A2 = 7').count(), 1, 10)
    expect(await cellsOf(viewer, id, place)).toEqual([[23]])
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
