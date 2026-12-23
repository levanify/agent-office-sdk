import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { agentOf, idIn, joins } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const named = (page: Page, name: string) => page.getByRole('button', { name, exact: true })
async function personal(page: Page) {
  await toCell(page, 'A1:C4')
  await named(page, 'Data').click({ timeout: 5000 })
  await page.getByRole('menuitem', { name: 'Personal filters' }).click({ timeout: 5000 })
  await named(page, 'Account views').click({ timeout: 5000 })
}
const second = async (page: Page) => {
  await toCell(page, 'A1')
  await page.keyboard.press('ArrowDown')
  return page.getByLabel('Go to a cell or a name').inputValue()
}
async function write(page: Page, at: string, value: string) {
  await toCell(page, at)
  await page.keyboard.type(value)
  await page.keyboard.press('Enter')
  await saved(page)
}
it('S13 filters one table in two editors, writes the same visible row and restores account views in a new tab [cap:SH-22]', async () => {
  const site = await Site.open()
  try {
    const team = await site.found()
    const boss = team.boss,
      alex = await joins(site.office, team, 'alex', 'editor')
    const http = overHttp(await agentOf(boss), site.address).caller
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Markets', in: team.shared }))
    await http.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Team', 'Budget', 'People'],
          ['East', 11, 2],
          ['Both', 13, 3],
          ['West', 17, 4],
        ],
      },
      { edit: 'setTable', range: 'Sheet1!A1:C4', name: 'Orders' },
    ])
    const path = '/files/' + id
    const a = await site.as(boss, path),
      b = await site.as(alex, path)
    for (const [page, excluded] of [
      [a.page, 'West'],
      [b.page, 'East'],
    ] as const) {
      await page.getByRole('grid').waitFor()
      await personal(page)
      await page.getByRole('textbox', { name: 'View name' }).fill('Mine')
      await page.getByRole('combobox', { name: 'Comparison' }).selectOption({ label: 'Does not equal' })
      await page.getByRole('textbox', { name: 'Show this value' }).fill(excluded)
      await named(page, 'Save to account').click({ timeout: 5000 })
      await named(page, 'Apply saved Mine').click({ timeout: 5000 })
      await page.getByRole('button', { name: /Clear my filter.*Mine/ }).waitFor({ timeout: 5000 })
    }
    expect(await second(a.page)).toBe('A2')
    expect(await second(b.page)).toBe('A3')
    await write(a.page, 'B3', '27')
    await until(() => cellsOf(http, id, 'Sheet1!B3:C3'), [[27, 3]])
    await write(b.page, 'C3', '8')
    await until(() => cellsOf(http, id, 'Sheet1!B3:C3'), [[27, 8]])
    await a.context.close()
    const again = await site.as(boss, path)
    await again.page.getByRole('grid').waitFor()
    await personal(again.page)
    await named(again.page, 'Remove saved Mine').click({ timeout: 5000 })
    await named(again.page, 'Undo account change').click({ timeout: 5000 })
    await named(again.page, 'Redo account change').click({ timeout: 5000 })
    await named(again.page, 'Undo account change').click({ timeout: 5000 })
    await named(again.page, 'Apply saved Mine').click({ timeout: 5000 })
    expect(await second(again.page)).toBe('A2')
    expect(await second(b.page)).toBe('A3')
    expect(await cellsOf(http, id, 'Sheet1!A2:C4')).toEqual([
      ['East', 11, 2],
      ['Both', 27, 8],
      ['West', 17, 4],
    ])
    expect([...a.problems, ...b.problems, ...again.problems]).toEqual([])
  } finally {
    await site.close()
  }
}, 120_000)
