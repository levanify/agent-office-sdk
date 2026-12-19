import { deepStrictEqual } from 'node:assert/strict'
import { servePage } from './sheet-editor-page.mjs'

const server = await servePage()
try {
  const { page, errors } = await server.open('empty')
  page.setDefaultTimeout(15_000)
  await page.evaluate(() => {
    globalThis.host.other([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Region', 'Quarter', 'Revenue'], ['East', 'Q1', 12], ['West', 'Q2', 20], ['East', 'Q2', 10]] }])
    globalThis.host.other([{ edit: 'setTable', range: 'Sheet1!A1:C4', name: 'Data' }])
  })
  const total = (value) => page.waitForFunction((expected) => {
    const sheet = globalThis.host.server().sheets[0]
    return (sheet.cell(sheet.rows.keyAt(8), sheet.columns.keyAt(10))?.typed ?? null) === expected
  }, value)
  const press = (name) => page.getByRole('button', { name, exact: true }).click()
  await page.locator('.ao-grid-scroll').first().click({ position: { x: 130, y: 100 } })
  await page.keyboard.press('Control+t')
  await page.getByLabel('Top left cell').fill('G4')
  await press('Create pivot')
  await total(42)
  await page.getByLabel('Trace pivot result').fill('J8')
  await page.getByText('3 source rows', { exact: true }).waitFor()
  await page.getByText('Sheet1!C3', { exact: true }).waitFor()
  await page.evaluate(() => globalThis.host.other([{ edit: 'setCells', at: 'Sheet1!C2', values: [[14]] }]))
  await page.getByText('Source changed. Refresh this pivot.').waitFor()
  await press('Refresh pivot')
  await total(44)
  await page.getByText('Pivot is current').waitFor()
  await press('Remove pivot')
  await total(null)
  await page.evaluate(() => globalThis.host.undo())
  await total(44)
  deepStrictEqual(errors, [])
  process.stdout.write('Chrome passed pivot creation, refresh, removal and undo.\n')
} finally { await server.close() }
