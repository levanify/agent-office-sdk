import { expect, it } from 'vitest'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, idIn, numberIn } from '../server/test-office.ts'
import { cellsOf, saved, until } from './hands.ts'
import { Site } from './site.ts'

it('S11 filters before creating a pivot by dragging both axes and summing an empty category [cap:SH-49] [cap:CMD-SPREADSHEET-SET-PIVOT]', async () => {
  const site = await Site.open({
    announced: {
      announced: {
        'edit spreadsheet setCells': '2026-12-20',
        'edit spreadsheet setTable': '2026-12-20',
        'edit spreadsheet setPivot': '2026-12-20',
      },
      able: {},
    },
  })
  try {
    const { boss, shared } = await site.found()
    const auth = await agentOf(boss)
    const http = overHttp(auth, site.address).caller
    const mcp = overMcp(auth, site.address)
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Open orders', in: shared }))
    const values = [
      ['Channel', 'Sales', 'Team', 'Quarter'],
      ['Open', 12, null, 'Q1'],
      ['Open', 3, null, 'Q1'],
      ['Open', 8, 'North', 'Q2'],
      ['Closed', 100, 'South', 'Q3'],
      ['Closed', 80, '(blank)', 'Q1'],
      ['Open', 2, 'North', 'Q1'],
    ]
    await http.edit(id, [
      { edit: 'setCells', at: 'Sheet1!A1', values },
      { edit: 'setCells', at: 'Sheet1!K2', values: [[91]] },
      { edit: 'setTable', range: 'Sheet1!A1:D7', name: 'Orders' },
    ])
    const revision = async () => numberIn(await http.read(id, { what: 'outline' }))
    const output = () => cellsOf(mcp, id, 'Sheet1!G2:J6')
    const { page } = await site.as(boss, '/files/' + id)
    await page.setViewportSize({ width: 1440, height: 1120 })
    await page.getByRole('grid').waitFor()
    await saved(page)
    await page.getByRole('button', { name: 'Insert and delete', exact: true }).click()
    await page.getByRole('menuitem', { name: /^Table/ }).click()
    const form = page.getByRole('group', { name: 'New pivot', exact: true })
    const create = form.getByRole('button', { name: 'Create pivot' })
    await create.waitFor()
    await form.evaluate((element) => element.scrollIntoView({ block: 'center' }))
    const group = (name: string) => form.getByRole('group', { name, exact: true })
    const drag = async (field: string, axis: string) => {
      const source = form.getByText(field, { exact: true }).and(form.locator('[draggable=true]'))
      await source.scrollIntoViewIfNeeded()
      const target = await group(axis).boundingBox()
      if (target === null) throw Error('Missing pivot area ' + axis)
      await source.hover()
      await page.mouse.down()
      await page.mouse.move(target.x + 14, target.y + 9, { steps: 15 })
      await page.mouse.up()
      expect(await group(axis).locator('option:checked').innerText()).toBe(field)
    }
    await drag('Team', 'Rows')
    await drag('Quarter', 'Columns')
    await drag('Sales', 'Values')
    expect(await group('Filters').count()).toBe(1)
    await drag('Channel', 'Filters')
    expect(await create.isDisabled()).toBe(true)
    const select = form.getByRole('combobox', { name: 'Filter field' })
    await select.selectOption({ label: 'Team' })
    expect(await form.getByRole('checkbox', { name: '(blank)', exact: true }).count()).toBe(1)
    expect(await form.getByRole('checkbox', { name: '"(blank)"', exact: true }).count()).toBe(1)
    await select.selectOption({ label: 'Channel' })
    await form.getByRole('checkbox', { name: '"Open"', exact: true }).press('Space')
    await form.getByRole('textbox', { name: 'Top left cell' }).fill('G2')
    expect(await revision()).toBe(1)
    await create.click()
    const expected = [
      ['sum of Sales', 'Quarter', null, null],
      ['Team', 'Q1', 'Q2', 'Grand Total'],
      ['North', 2, 8, 10],
      ['(blank)', 15, null, 15],
      ['Grand Total', 17, 8, 25],
    ]
    await until(output, expected)
    expect(await revision()).toBe(2)
    expect(await cellsOf(http, id, 'Sheet1!K2')).toEqual([[91]])
    await page.getByRole('button', { name: /^Undo \(/ }).click()
    await until(revision, 3)
    expect(await cellsOf(http, id, 'Sheet1!G2')).toEqual([[null]])
    await page.getByRole('button', { name: /^Redo \(/ }).click()
    await until(revision, 4)
    expect(await output()).toEqual(expected)
    expect(await http.tryEdit(id, [{ edit: 'setPivot', at: 'Sheet1!G2', filter: null }])).toHaveProperty(
      'refused',
      'in_the_way',
    )
    expect(await revision()).toBe(4)
    expect(await output()).toEqual(expected)
  } finally {
    await site.close()
  }
}, 120000)
