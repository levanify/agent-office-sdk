import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { cellsOf, saved, until } from './hands.ts'
import { Site } from './site.ts'

it('N05 keeps the caret inside a formula when keyboard search closes [cap:EDITOR-FORMULA-CARET]', async () => {
  const site = await Site.open({ announced: { announced: { 'edit spreadsheet setCells': '2026-12-20' }, able: {} } })
  try {
    const { boss, shared } = await site.found()
    const http = overHttp(await agentOf(boss), site.address).caller
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Keyboard', in: shared }))
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[5]] }])
    const { page } = await site.as(boss, `/files/${id}`)
    await page.getByRole('grid').waitFor()
    await saved(page)
    await page.getByRole('button', { name: 'Functions', exact: true }).click()
    const search = page.getByRole('searchbox', { name: 'Search functions' })
    await search.fill('sum')
    await search.press('Enter')
    const field = page.getByRole('textbox', { name: 'Cell A1', exact: true })
    expect(await field.inputValue()).toBe('=SUM()')
    await page.keyboard.insertText('17,25')
    expect(await field.inputValue()).toBe('=SUM(17,25)')
    expect(await cellsOf(http, id, 'Sheet1!A1')).toEqual([[5]])
    await page.keyboard.press('Enter')
    await until(() => cellsOf(http, id, 'Sheet1!A1'), [[42]], 10)
  } finally { await site.close() }
}, 90_000)
