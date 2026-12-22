import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { cellsOf, saved, until } from './hands.ts'
import { Site } from './site.ts'

it('S15 S21 restores a saved scenario alongside a two-input sensitivity grid without table permissions [cap:SH-62] [cap:CMD-SPREADSHEET-SET-SCENARIO] [cap:CMD-SPREADSHEET-SET-SENSITIVITY-TABLE]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet setCells': '2026-12-20',
        'edit spreadsheet setSensitivityTable': '2026-12-20',
        'edit spreadsheet setScenario': '2026-12-20',
      },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found()
    const auth = await agentOf(boss)
    const http = overHttp(auth, site.address).caller
    const mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Prices', in: shared }))
    await http.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [12, null, '=A3', 1, 2],
          [3, null, 100],
          ['=A1*A2+1', null, 200],
        ],
      },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    const formulas = page.getByRole('button', { name: 'Formulas', exact: true })
    await formulas.click()
    await page.getByRole('menuitem', { name: 'Sensitivity table', exact: true }).click()
    const dialog = page.getByRole('dialog', { name: 'Make a sensitivity table' })
    await dialog.getByRole('textbox', { name: /The whole table/ }).fill('C1:E3')
    await dialog.getByRole('textbox', { name: /Values along the top/ }).fill('A2')
    await dialog.getByRole('textbox', { name: /Values down the left/ }).fill('A1')
    await dialog.getByRole('button', { name: 'Make it', exact: true }).press('Enter')
    const expected = [100, 200].map((price) => [1, 2].map((units) => price * units + 1))
    const grid = () => cellsOf(mcp, id, 'Sheet1!D2:E3')
    const result = () => cellsOf(http, id, 'Sheet1!A1:A3')
    await until(grid, expected, 12)
    const base = [[12], [3], [37]],
      growth = [[22], [5], [111]]
    expect(await result()).toEqual(base)
    await formulas.click()
    const command = page.getByRole('menuitem', { name: 'Scenarios', exact: true })
    expect(await command.count()).toBe(1)
    await command.click()
    const panel = page.getByRole('region', { name: 'Scenarios', exact: true })
    expect(await page.getByRole('region', { name: 'Pivot tables' }).count()).toBe(0)
    expect(await page.getByRole('button', { name: 'Make a table of these cells' }).count()).toBe(0)
    await panel.getByRole('textbox', { name: 'Scenario name' }).fill('Base')
    await panel.getByRole('textbox', { name: 'Input cells' }).fill('A1, A2')
    await panel.getByRole('button', { name: 'Save scenario' }).press('Enter')
    await panel.getByText('Base', { exact: true }).waitFor()
    await saved(page)
    await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[22], [5]] }])
    await until(result, growth, 12)
    await panel.getByText('Base', { exact: true }).press('Enter')
    await panel.getByText('Sheet1!A1 · saved 12 · now 22', { exact: true }).waitFor({ timeout: 10000 })
    await panel.getByText('Sheet1!A2 · saved 3 · now 5', { exact: true }).waitFor({ timeout: 10000 })
    await panel.getByRole('button', { name: 'Restore scenario' }).press('Enter')
    await until(result, base, 12)
    expect(await grid()).toEqual(expected)
    await page.getByRole('button', { name: /^Undo \(/ }).click()
    await until(result, growth, 12)
    await page.getByRole('button', { name: /^Redo \(/ }).click()
    await until(result, base, 12)
    expect(await grid()).toEqual(expected)
  } finally {
    await site.close()
  }
}, 120_000)
