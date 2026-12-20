import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { cellsOf, saved, until } from './hands.ts'
import { Site } from './site.ts'

it('N12 inserts a spill from function search and restores it after undo [cap:EDITOR-FORMULAS]', async () => {
  const site = await Site.open({ announced: { announced: { 'edit spreadsheet setCells': '2026-12-20' }, able: {} } })
  try {
    const { boss, shared } = await site.found(), auth = await agentOf(boss)
    const http = overHttp(auth, site.address).caller, mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Picker', in: shared }))
    const source = [[11, 12], [21, 22]]
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: source }])
    const { page } = await site.as(boss, `/files/${id}`)
    await page.getByRole('grid').waitFor()
    await saved(page)
    await page.getByRole('button', { name: 'Functions', exact: true }).click()
    const search = page.getByRole('searchbox', { name: 'Search functions' })
    await search.fill('no_such_formula')
    const use = page.getByRole('button', { name: 'Use it', exact: true })
    expect(await use.isDisabled()).toBe(true)
    await search.fill('choosecols')
    expect(await page.getByRole('option', { name: 'CHOOSECOLS', exact: true }).count()).toBe(1)
    await use.click()
    await page.keyboard.insertText('B1:C2,-1')
    await page.keyboard.press('Enter')
    await until(() => cellsOf(http, id, 'Sheet1!A1:A2'), [[12], [22]], 10)
    await page.getByRole('button', { name: /^Undo \(/ }).click()
    await until(() => cellsOf(mcp, id, 'Sheet1!A1:A2'), [[null], [null]], 10)
    await page.getByRole('button', { name: /^Redo \(/ }).click()
    await until(() => cellsOf(mcp, id, 'Sheet1!A1:A2'), [[12], [22]], 10)
    expect(await cellsOf(http, id, 'Sheet1!B1:C2')).toEqual(source)
  } finally { await site.close() }
}, 90_000)
