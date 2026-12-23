import { expect, it } from 'vitest'
import { given, importCopy } from '../server/changed-in-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, company, idIn, joins, numberIn } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('N05 A07 replaces an entire fixed array from a result and repeats a seed after concurrent redraw [cap:SH-40] [cap:SH-41]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet setCells': '2026-12-20',
        'edit spreadsheet setArrayFormula': '2026-12-20',
        'edit spreadsheet setCalculation': '2026-12-20',
        'edit spreadsheet recalculate': '2026-12-20',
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
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Matrices', in: acme.shared }))
    const place = 'Sheet1!D2',
      range = 'Sheet1!C1:D2',
      draws = 'Sheet1!F1:G2'
    const fixed = { edit: 'setArrayFormula', range, formula: '=A1:B2*2' }
    for (const client of [http, mcp])
      for (const name of ['setCalculation', 'setArrayFormula', 'recalculate'])
        expect(await client.do('fetch', { id, what: 'capabilities', place: name })).toMatchObject({
          operations: [{ name, permission: 'allowed' }],
        })
    await mcp.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [1, 2],
          [3, 4],
        ],
      },
      { edit: 'setCalculation', seed: 0 },
      { edit: 'setCells', at: 'Sheet1!F1', values: [['=RANDARRAY(2,2)']] },
    ])
    await http.edit(id, [fixed])
    const zero = await cellsOf(http, id, draws)
    expect(zero).toEqual([
      [expect.any(Number), expect.any(Number)],
      [expect.any(Number), expect.any(Number)],
    ])
    const { page, problems } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    const form = async (name: RegExp) => {
      await page.getByRole('button', { name: 'Formulas', exact: true }).click({ timeout: 8000 })
      await page.getByRole('menuitem', { name }).click({ timeout: 8000 })
    }
    await toCell(page, 'D2')
    await form(/^Fixed array formula/)
    const entry = page.getByLabel('Array formula', { exact: true })
    expect(await page.getByLabel('Result range', { exact: true }).inputValue({ timeout: 8000 })).toBe('C1:D2')
    expect(await entry.inputValue({ timeout: 8000 })).toBe('=A1:B2*2')
    await entry.fill('=A1:B2*3')
    await page.getByRole('button', { name: 'Apply array', exact: true }).click({ timeout: 8000 })
    await until(
      () => cellsOf(http, id, range),
      [
        [3, 6],
        [9, 12],
      ],
      10,
    )
    await saved(page)
    const cell = { fixedArray: { origin: 'C1', range: 'C1:D2' }, value: 12 }
    for (const client of [http, mcp, viewer]) {
      expect(await client.read(id, { place })).toMatchObject({ cells: [[cell]] })
      expect(await client.read(id, { what: 'object', place })).toMatchObject({ objects: [{ cell }] })
    }
    expect(await stranger.send('fetch', { id, what: 'object', place })).toHaveProperty('refused', 'not_found')
    expect(await viewer.tryEdit(id, [fixed])).toHaveProperty('refused', 'not_allowed')
    expect(await http.tryEdit(id, [{ ...fixed, range: place }])).toHaveProperty('refused', 'part_of_array')
    expect(await mcp.tryEdit(id, [{ edit: 'setCalculation', seed: 4294967296 }])).toHaveProperty('refused', 'invalid')
    const copy = await importCopy(boss, id, 'xlsx', await given(http, id), acme.shared)
    expect(await mcp.read(copy, { place })).toMatchObject({ cells: [[cell]] })
    await mcp.edit(copy, [fixed])
    expect(await cellsOf(http, copy, range)).toEqual([
      [2, 4],
      [6, 8],
    ])
    await form(/^How this file calculates/)
    const seed = page.getByLabel('Random seed', { exact: true })
    await seed.fill('4294967296', { timeout: 8000 })
    const save = page.getByRole('dialog').getByRole('button', { name: 'Save', exact: true })
    expect(await save.isDisabled()).toBe(true)
    await seed.fill('4294967295')
    await save.click({ timeout: 8000 })
    await until(async () => JSON.stringify(await cellsOf(http, id, draws)) !== JSON.stringify(zero), true, 10)
    const last = await cellsOf(mcp, id, draws)
    const seen = await mcp.read(id, { place: draws })
    const request = {
      id,
      request: idIn(seen, 'request'),
      seen: [idIn(seen, 'seen')],
      baseRevision: numberIn(seen),
      changeId: mcp.changeId(),
      edits: [{ edit: 'recalculate', random: true }],
    }
    const [one, replay] = await Promise.all([mcp.do('edit', request), http.do('edit', request)])
    expect(replay).toMatchObject({ change: idIn(one, 'change'), revision: numberIn(seen) + 1 })
    expect(await cellsOf(viewer, id, draws)).toEqual(zero)
    const undo = await http.do('undo', { of: [idIn(one, 'change')] })
    expect(await cellsOf(mcp, id, draws)).toEqual(last)
    await mcp.do('undo', { of: [idIn(undo, 'change')] })
    expect(await cellsOf(http, id, draws)).toEqual(zero)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
