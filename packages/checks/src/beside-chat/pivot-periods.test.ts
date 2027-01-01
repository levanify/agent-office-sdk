import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn, listIn } from '../server/test-office.ts'
import { cellsOf, saved, until } from './hands.ts'
import { Site } from './site.ts'

it('S11 selects whole quarters with keyboard handles across New Year and reopens the same linked timeline [cap:SH-53] [cap:CMD-SPREADSHEET-SET-PIVOT]', async () => {
  const announced = Object.fromEntries(
    ['setTable', 'setPivot', 'setCells'].map((name) => ['edit spreadsheet ' + name, '2026-12-20']),
  )
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const { boss, shared } = await site.found(),
      auth = await agentOf(boss),
      http = overHttp(auth, site.address).caller,
      mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Calendar', in: shared }))
    const values = [
      ['Team', 'Date', 'Sales'],
      ['A', 45565.9, 100],
      ['A', 45575, 2],
      ['A', 45657.9, 4],
      ['A', 45658, 8],
      ['A', 45744.75, 16],
      ['A', 45748, 200],
    ]
    const pivot = {
      edit: 'setPivot',
      at: 'Sheet1!F2',
      source: 'Sheet1!A1:C7',
      rows: 'Team',
      columns: 'Date',
      values: 'Sales',
      columnDates: 'quarter',
    }
    await http.edit(id, [
      { edit: 'setCells', at: 'Sheet1!A1', values },
      pivot,
      { ...pivot, at: 'Sheet1!N2', aggregate: 'count', filtersFrom: pivot.at },
    ])
    const { page } = await site.as(boss, '/files/' + id)
    const unit = page.getByRole('combobox', { name: 'Timeline unit' })
    const start = page.getByRole('slider', { name: 'First included date' })
    const finish = page.getByRole('slider', { name: 'Last included date' })
    const range = async () => [
      await page.getByLabel('From date').inputValue(),
      await page.getByLabel('Through date').inputValue(),
    ]
    const open = async () => {
      await page.getByRole('grid').waitFor()
      await saved(page)
      await page.getByRole('button', { name: 'Insert and delete', exact: true }).click({ timeout: 8000 })
      await page.getByRole('menuitem', { name: /^Table/ }).click({ timeout: 8000 })
      await page.getByText('Analyze Sheet1!F2', { exact: true }).click({ timeout: 8000 })
    }
    await open()
    await page.getByRole('combobox', { name: 'Date field' }).selectOption('Date')
    expect(await unit.count()).toBe(1)
    expect(await unit.inputValue()).toBe('day')
    await unit.selectOption('quarter')
    expect(await range()).toEqual(['2024-07-01', '2025-06-30'])
    await start.press('ArrowRight')
    await finish.press('ArrowLeft')
    expect(await range()).toEqual(['2024-10-01', '2025-03-31'])
    await page.getByRole('button', { name: 'Apply analysis' }).click()
    await until(() => cellsOf(http, id, 'Sheet1!I5'), [[30]], 10)
    expect(await cellsOf(mcp, id, 'Sheet1!Q5')).toEqual([[4]])
    const drill = listIn(
      await mcp.read(id, { what: 'trace', place: 'Sheet1!I5' }),
      'sources',
      Schema.Struct({ place: Schema.String }),
    )
    expect(drill.map((x) => x.place)).toEqual(['Sheet1!I5', 'Sheet1!C3', 'Sheet1!C4', 'Sheet1!C5', 'Sheet1!C6'])
    await page.reload()
    await open()
    expect(await unit.inputValue()).toBe('quarter')
    expect(await range()).toEqual(['2024-10-01', '2025-03-31'])
    await start.press('End')
    expect(await range()).toEqual(['2025-04-01', '2025-06-30'])
    await finish.press('Home')
    expect(await range()).toEqual(['2024-07-01', '2024-09-30'])
    await unit.selectOption('year')
    expect(await range()).toEqual(['2024-01-01', '2024-12-31'])
    await unit.selectOption('month')
    await finish.press('ArrowLeft')
    expect(await page.getByLabel('Through date').inputValue()).toBe('2024-10-31')
  } finally {
    await site.close()
  }
}, 120000)
