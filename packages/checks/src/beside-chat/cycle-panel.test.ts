import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, numberIn } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

async function setup() {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet setCells': '2026-12-20',
        'edit spreadsheet setCalculation': '2026-12-20',
        'edit spreadsheet goalSeek': '2026-12-20',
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
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Solver', in: acme.shared }))

    return { site, boss, id, http, mcp, viewer, stranger }
  } catch (error) {
    await site.close()
    throw error
  }
}
it('N10 A07 shows the selected cycle status and final change on its authorized reads and settings [cap:SH-45]', async () => {
  const { site, boss, id, http, mcp, viewer, stranger } = await setup()
  try {
    await mcp.edit(id, [{ edit: 'setCalculation', loops: true, loopCount: 7, loopChange: 0.2 }])
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['=A1/2+1', '=B1+1']] }])
    const { page, problems } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    const inspect = async (at: string, text: string): Promise<void> => {
      await toCell(page, at)
      await page.getByRole('button', { name: 'Formulas', exact: true }).click({ timeout: 8000 })
      await page.getByRole('menuitem', { name: /^How this file calculates/ }).click({ timeout: 8000 })
      const dialog = page.getByRole('dialog', { name: 'How this file calculates' })
      await dialog.waitFor({ timeout: 8000 })
      expect(await dialog.getByText(text, { exact: true }).count()).toBe(1)
      await dialog.getByRole('button', { name: 'Cancel' }).click()
    }
    await inspect('B1', 'B1 reached the limit after 7 rounds. Last change 1.')
    const place = 'Sheet1!B1',
      cell = { iteration: { state: 'limit', rounds: 7, residual: 1 } }
    for (const client of [http, mcp, viewer]) {
      expect(await client.read(id, { place })).toMatchObject({ cells: [[cell]] })
      expect(await client.read(id, { place, what: 'object' })).toMatchObject({ objects: [{ cell }] })
    }
    expect(await stranger.send('fetch', { id, place, what: 'object' })).toHaveProperty('refused', 'not_found')
    expect(await viewer.tryEdit(id, [{ edit: 'setCalculation', loops: false }])).toHaveProperty(
      'refused',
      'not_allowed',
    )
    expect(await mcp.tryEdit(id, [{ edit: 'setCalculation', loopCount: 0 }])).toHaveProperty('refused', 'invalid')
    await http.edit(id, [{ edit: 'setCells', at: place, values: [['=B1/2+1']] }])
    await until(
      async () => {
        const shown = await mcp.read(id, { place })
        return JSON.stringify(shown['cells']).includes('"converged"')
      },
      true,
      10,
    )
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
it('N12 A07 enters bounded payment targets and preserves the accepted result after refusal and retry [cap:SH-61]', async () => {
  const { site, boss, id, http, mcp, viewer, stranger } = await setup()
  try {
    const input = 'Sheet1!A1',
      result = 'Sheet1!B1',
      range = 'Sheet1!A1:B1'
    await mcp.edit(id, [{ edit: 'setCells', at: input, values: [[1200, '=PMT(0,12,-A1)']] }])
    const { page, problems } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    await toCell(page, 'B1')
    await page.getByRole('button', { name: 'Formulas', exact: true }).click({ timeout: 8000 })
    await page.getByRole('menuitem', { name: /^Find an input for a result/ }).click({ timeout: 8000 })
    const dialog = page.getByRole('dialog', { name: 'Find an input for a result' })
    await dialog.getByLabel('Equal to').fill('175', { timeout: 8000 })
    await dialog.getByLabel('By changing the number in').fill('A1')
    expect(await dialog.getByLabel('Allowed difference').count()).toBe(1)
    const save = dialog.getByRole('button', { name: 'Find it' })
    await dialog.getByLabel('Lowest input').fill('3001')
    await dialog.getByLabel('Highest input').fill('3000')
    expect(await save.isDisabled()).toBe(true)
    await dialog.getByLabel('Lowest input').fill('0')
    await dialog.getByLabel('Allowed difference').fill('0')
    expect(await save.isDisabled()).toBe(true)
    await dialog.getByLabel('Allowed difference').fill('0.000000001')
    await dialog.getByLabel('Maximum attempts').fill('1001')
    expect(await save.isDisabled()).toBe(true)
    await dialog.getByLabel('Maximum attempts').fill('80')
    await save.click({ timeout: 8000 })
    await until(
      async () => {
        const value = (await cellsOf(http, id, result))[0]
        return Array.isArray(value) && typeof value[0] === 'number' && Math.abs(value[0] - 175) < 1e-8
      },
      true,
      10,
    )
    const solved = await cellsOf(mcp, id, range)
    expect(solved).toEqual([[expect.closeTo(2100, 6), expect.closeTo(175, 8)]])
    const goal = { edit: 'goalSeek', input, result, wanted: 100, from: 0, to: 3000, tries: 80, close: 1e-9 }
    for (const client of [http, mcp]) {
      expect(await client.do('fetch', { id, what: 'capabilities', place: 'goalSeek' })).toMatchObject({
        operations: [{ name: 'goalSeek', permission: 'allowed' }],
      })
      expect(await client.tryEdit(id, [{ ...goal, wanted: 300 }])).toHaveProperty('refused', 'not_found')
      expect(await cellsOf(client, id, range)).toEqual(solved)
    }
    expect(await viewer.tryEdit(id, [goal])).toHaveProperty('refused', 'not_allowed')
    expect(await stranger.send('fetch', { id, place: range, what: 'content' })).toHaveProperty('refused', 'not_found')
    const seen = await http.read(id, { place: range })
    const request = {
      id,
      request: idIn(seen, 'request'),
      seen: [idIn(seen, 'seen')],
      baseRevision: numberIn(seen),
      changeId: mcp.changeId(),
      edits: [goal],
    }
    const [one, replay] = await Promise.all([http.do('edit', request), mcp.do('edit', request)])
    expect(replay).toMatchObject({ change: idIn(one, 'change'), revision: numberIn(seen) + 1 })
    const prior = await cellsOf(viewer, id, range)
    expect(prior).toEqual([[expect.closeTo(1200, 6), expect.closeTo(100, 8)]])
    const undo = await http.do('undo', { of: [idIn(one, 'change')] })
    expect(await cellsOf(mcp, id, range)).toEqual(solved)
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    expect(await cellsOf(http, id, range)).toEqual(prior)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
