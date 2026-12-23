import { expect, it } from 'vitest'
import { idIn } from '../server/test-office.ts'
import { saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('S05 S21 changes the cells of the sheet that is shown now after a panel was opened on another sheet [cap:SH-62] [cap:SH-20]', async () => {
  const names = ['setCells', 'addSheet', 'setScenario', 'setTextStyle']
  const announced = Object.fromEntries(names.map((name) => ['edit spreadsheet ' + name, '2026-12-20']))
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Shown now', in: shared }))
    await boss.edit(id, [{ edit: 'addSheet', name: 'Later' }])
    await boss.edit(id, [
      { edit: 'setCells', at: 'Sheet1!A1', values: [['First words', 12]] },
      { edit: 'setCells', at: 'Later!A1', values: [['Later words', 70]] },
    ])
    const { page } = await site.as(boss, '/files/' + id, { width: 1440, height: 900 })
    await page.getByRole('grid').waitFor()
    const on = async (sheet: string) => {
      await page.getByRole('tab', { name: sheet, exact: true }).click()
      await toCell(page, 'A1')
    }
    const bold = async (sheet: string) =>
      JSON.stringify(await boss.read(id, { what: 'object', place: sheet + '!A1' })).includes('"bold":true')
    await on('Sheet1')
    await page.keyboard.press('ControlOrMeta+1')
    const words = page.getByRole('textbox', { name: /Select the text to format/ })
    await until(() => words.inputValue(), 'First words')
    await on('Later')
    await until(() => words.inputValue(), 'Later words')
    await words.focus()
    await page.keyboard.press('ControlOrMeta+a')
    await page.getByRole('button', { name: 'Bold selection', exact: true }).click()
    await until(async () => [await bold('Sheet1'), await bold('Later')], [false, true], 12)

    await on('Sheet1')
    await page.getByRole('button', { name: 'Formulas', exact: true }).click()
    await page.getByRole('menuitem', { name: 'Scenarios', exact: true }).click()
    const panel = page.getByRole('region', { name: 'Scenarios', exact: true })
    await until(() => panel.getByRole('textbox', { name: 'Input cells' }).inputValue(), 'A1')
    await on('Later')
    await panel.getByRole('textbox', { name: 'Input cells' }).fill('B1')
    await panel.getByRole('textbox', { name: 'Scenario name' }).fill('Now')
    await panel.getByRole('button', { name: 'Save scenario', exact: true }).click()
    await panel.getByText('Now', { exact: true }).click({ timeout: 10_000 })
    await panel.getByText('Later!B1 · saved 70 · now 70', { exact: true }).waitFor({ timeout: 10_000 })
    await saved(page)
    expect(await panel.getByText(/^Sheet1!B1/).count()).toBe(0)
  } finally {
    await site.close()
  }
}, 120_000)
