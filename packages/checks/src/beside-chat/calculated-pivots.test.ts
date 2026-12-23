import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { cellsOf, saved, until } from './hands.ts'
import { Site } from './site.ts'
import { at, expression, pivot, report, values, type Scenario } from '../engines/pivot-profit.ts'

it('S11 changes a pivot formula and its subtotal scope, reopens the editor and clears the measure [cap:SH-54] [cap:CMD-SPREADSHEET-SET-PIVOT]', async () => {
  const announced = Object.fromEntries(
    ['setCells', 'setPivot'].map((name) => ['edit spreadsheet ' + name, '2026-12-20']),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Margin', in: shared }))
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values }, pivot])
    const { page } = await site.as(boss, '/files/' + id)
    const field = page.getByRole('checkbox', { name: 'Calculated measure', exact: true })
    const formula = page.getByRole('textbox', { name: 'Measure formula' })
    const scope = page.getByRole('combobox', { name: 'Calculate', exact: true })
    const open = async () => {
      await page.getByRole('grid').waitFor()
      await saved(page)
      const heading = page.getByText('Analyze ' + at, { exact: true })
      if (!(await heading.isVisible())) {
        await page.getByRole('button', { name: 'Insert and delete', exact: true }).click({ timeout: 8000 })
        await page.getByRole('menuitem', { name: 'Pivot table', exact: true }).click({ timeout: 8000 })
      }
      if (!(await field.isVisible())) await heading.press('Enter')
    }
    const inspect = async (scenario: Scenario) => {
      const area = 'Sheet1!G4:I6'
      await until(() => cellsOf(http, id, area), report(scenario), 10)
      expect(await cellsOf(mcp, id, area)).toEqual(report(scenario))
    }
    const apply = async (scenario: Scenario) => {
      await page.getByRole('button', { name: 'Apply analysis' }).press('Enter')
      await inspect(scenario)
    }
    await inspect('plain')
    await open()
    await field.press('Space')
    await page.getByRole('textbox', { name: 'Calculation name' }).fill(expression.name)
    await formula.fill(expression.formula)
    expect(await scope.inputValue()).toBe('group')
    await apply('group')
    await open()
    await scope.selectOption('row')
    await apply('row')
    await page.reload()
    await open()
    expect(await scope.inputValue()).toBe('row')
    expect(await formula.inputValue()).toContain('[Cost]')
    await formula.fill('[Sales]-[Cost]')
    await apply('amount')
    await page.getByRole('button', { name: /^Undo \(/ }).click()
    await inspect('row')
    await page.getByRole('button', { name: /^Redo \(/ }).click()
    await inspect('amount')
    await open()
    await field.press('Space')
    await apply('plain')
  } finally {
    await site.close()
  }
}, 120000)
