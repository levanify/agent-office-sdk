import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('S18 honors a permitted link on reload and starts at the first permitted address without one [cap:SH-70]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Reload', [[5, 8]], shared)
    const protect = { edit: 'protectSheet', on: true, allowed: ['selectUnlockedCells'] }
    await boss.edit(id, [
      { edit: 'addSheet', name: 'Details' },
      { edit: 'setHidden', rows: 'Sheet1!2:2', hidden: true },
      { ...protect, sheet: 'Sheet1', editable: ['Sheet1!C2', 'Sheet1!H600000', 'Sheet1!B3'] },
      { ...protect, sheet: 'Details', editable: 'Details!D:D' },
    ])
    const path = '/files/' + id
    const { page } = await site.as(boss, path)
    const url = site.address + path
    const current = async () => {
      await page.getByRole('grid').waitFor()
      return page.getByLabel('Go to a cell or a name').inputValue()
    }
    const place = (value: string) => new URL(value).searchParams.get('place')
    const here = async () => place(page.url())
    expect(await current()).toBe('B3')
    await toCell(page, 'H600000')
    expect(await current()).toBe('H600000')
    await page.getByRole('tab', { name: 'Details', exact: true }).click()
    expect(await current()).toBe('D1')
    await until(here, 'Details!D1')
    await page.getByRole('tab', { name: 'Sheet1', exact: true }).click()
    expect(await current()).toBe('H600000')
    const before = await here()
    const navigation = await page.reload()
    if (navigation === null) throw new Error('Reload did not navigate')
    const navigated = place(navigation.url())
    const opened = await current()
    process.stdout.write('SHEET_RELOAD ' + JSON.stringify({ before, navigated, opened }) + '\n')
    expect(['Details!D1', 'Sheet1!H600000']).toContain(navigated)
    expect(opened).toBe(navigated?.split('!')[1])
    for (const [address, expected] of [
      ['Details!D1', 'D1'],
      ['Sheet1!H600000', 'H600000'],
      ['Sheet1!A1', 'B3'],
      ['Details!A1', 'D1'],
      ['', 'B3'],
    ] as const) {
      await page.goto(address === '' ? url : url + '?place=' + encodeURIComponent(address))
      const actual = await current()
      process.stdout.write('SHEET_OPEN ' + JSON.stringify({ address, actual }) + '\n')
      expect(actual).toBe(expected)
    }
  } finally {
    await site.close()
  }
}, 120000)
