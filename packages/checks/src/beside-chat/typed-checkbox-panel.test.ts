import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const button = (page: Page, name: string) => page.getByRole('button', { name, exact: true })
const checkbox = (page: Page, name: string) => page.getByRole('checkbox', { name, exact: true })

it('S25 writes number checkbox values from the rule form and the grid and tells blank and invalid cells apart [cap:SH-25] [cap:CMD-SPREADSHEET-SET-INPUT-RULE]', async () => {
  const site = await Site.open()
  try {
    const team = await site.found(),
      http = overHttp(await agentOf(team.boss), site.address).caller
    const id = idIn(await team.boss.do('create', { type: 'spreadsheet', title: 'Fees', in: team.shared }))
    await http.edit(id, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [[7.5, '=SUM(A1:A4)'], [0], [null], [{ kind: 'text', text: '7.5' }]],
      },
    ])
    const { page, context, problems } = await site.as(team.boss, '/files/' + id)
    try {
      await page.getByRole('grid').waitFor()
      await toCell(page, 'A1:A4')
      await button(page, 'Data').click({ timeout: 8000 })
      await page.getByRole('menuitem', { name: 'Rules for typing' }).click({ timeout: 8000 })
      await button(page, 'Add a rule for the chosen cells').click({ timeout: 8000 })
      await page.getByLabel('The cells take').selectOption({ label: 'Checkbox' })
      await page.getByLabel('Checked', { exact: true }).fill('7.5')
      await page.getByLabel('Unchecked', { exact: true }).fill('0')
      await button(page, 'Add').click({ timeout: 8000 })
      await saved(page)
      const stored = await http.do('fetch', { id, what: 'content', place: 'Sheet1!A1:A4' })
      const pair = { checked: 7.5, unchecked: 0 }
      expect(stored['cells']).toMatchObject([
        [{ checkbox: { ...pair, state: 'checked' } }],
        [{ checkbox: { ...pair, state: 'unchecked' } }],
        [{ checkbox: { ...pair, state: 'blank' } }],
        [{ checkbox: { ...pair, state: 'invalid' } }],
      ])
      await toCell(page, 'A4')
      expect(await checkbox(page, 'Not 7.5 or 0').isChecked()).toBe(false)
      await toCell(page, 'A3')
      expect(await checkbox(page, 'Empty').isChecked()).toBe(false)
      await checkbox(page, 'Empty').check({ timeout: 8000 })
      await until(() => cellsOf(http, id, 'Sheet1!A3:B3'), [[7.5, null]], 10)
      await until(() => cellsOf(http, id, 'Sheet1!B1'), [[15]], 10)
      await checkbox(page, '7.5').uncheck({ timeout: 8000 })
      await until(() => cellsOf(http, id, 'Sheet1!B1'), [[7.5]], 10)
      await until(() => cellsOf(http, id, 'Sheet1!A3'), [[0]], 10)
      await page.keyboard.press('ControlOrMeta+z')
      await until(() => cellsOf(http, id, 'Sheet1!B1'), [[15]], 10)
      expect(problems).toEqual([])
    } finally {
      await context.close()
    }
  } finally {
    await site.close()
  }
}, 240_000)
