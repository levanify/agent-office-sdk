import { deepStrictEqual } from 'node:assert/strict'
import { servePage } from './sheet-editor-page.mjs'

const server = await servePage()
try {
  const { page, errors } = await server.open('empty')
  page.setDefaultTimeout(15_000)
  await page.evaluate(() => globalThis.host.other([{ edit: 'setCells', at: 'Sheet1!A1', values: [[12, 3, '=A1*B1']] }]))
  await page.locator('.ao-grid-scroll').first().click({ position: { x: 130, y: 100 } })
  await page.keyboard.press('Control+t')
  const press = (name) => page.getByRole('button', { name, exact: true }).click()
  await page.getByLabel('Scenario name').fill('Base')
  await page.getByLabel('Input cells', { exact: true }).fill('A1, B1')
  await press('Save scenario')
  await page.waitForFunction(() => globalThis.host.server().sheets[0].parts.scenarios?.length === 1)
  const scenario = page.getByText('Base', { exact: true })
  await scenario.click()
  await page.evaluate(() => globalThis.host.other([{ edit: 'setCells', at: 'Sheet1!A1', values: [[20, 5]] }]))
  const saved = page.getByText('Sheet1!A1 · saved 12 · now 20')
  await saved.waitFor()
  await press('Restore scenario')
  await page.getByText('Sheet1!A1 · saved 12 · now 12').waitFor()
  await page.getByText('Sheet1!B1 · saved 3 · now 3').waitFor()
  await page.waitForFunction(() => {
    const sheet = globalThis.host.server().sheets[0]
    return sheet.cell(sheet.rows.keyAt(1), sheet.columns.keyAt(1))?.typed === 12
  })
  await page.evaluate(() => globalThis.host.undo())
  await saved.waitFor()
  await press('Remove scenario')
  await scenario.waitFor({ state: 'detached' })
  await page.waitForFunction(() => globalThis.host.server().sheets[0].parts.scenarios === undefined)
  await page.keyboard.press('Escape')
  await press('Formulas')
  await page.getByText('Find an input for a result', { exact: true }).click()
  await page.getByLabel('Make the result in').fill('C1')
  await page.getByLabel('Equal to').fill('150')
  await page.getByLabel('By changing the number in').fill('A1')
  await press('Find it')
  const waitForInput = (value) => page.waitForFunction((wanted) => {
    const sheet = globalThis.host.server().sheets[0]
    return Math.abs(sheet.cell(sheet.rows.keyAt(1), sheet.columns.keyAt(1))?.typed - wanted) < 0.001
  }, value)
  await waitForInput(30)
  await page.evaluate(() => globalThis.host.undo())
  await waitForInput(20)
  const openFormula = async (label) => {
    await press('Formulas')
    await page.getByText(label, { exact: true }).click()
  }
  await openFormula('How this file calculates')
  await page.getByLabel('Random seed').fill('37')
  await press('Save')
  await page.waitForFunction(() => globalThis.host.server().calculation.random === 37)
  const fixed = async (formula, result) => {
    await openFormula('Fixed array formula')
    await page.getByLabel('Result range').fill('E1:F1')
    await page.getByLabel('Array formula', { exact: true }).fill(formula)
    await press('Apply array')
    await page.waitForFunction((value) => {
      const sheet = globalThis.host.server().sheets[0]
      return sheet.cell(sheet.rows.keyAt(1), sheet.columns.keyAt(6))?.result?.value === value
    }, result)
  }
  await fixed('=A1:B1*2', 10)
  await fixed('=A1:B1*3', 15)
  deepStrictEqual(errors, [])
  process.stdout.write('Chrome passed capture, compare, restore, undo and removal of a two-input scenario, Goal Seek and undo, changing the random seed and replacing a fixed array.\n')
} finally { await server.close() }
