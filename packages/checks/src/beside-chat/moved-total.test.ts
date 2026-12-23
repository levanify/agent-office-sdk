import { expect, it } from 'vitest'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W03 updates a settled link when a remote insertion moves the selected total [cap:DO-35]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Moved totals' }))
    await boss.edit(id, [
      {
        edit: 'addTable',
        where: 'end',
        headingRows: 1,
        totalRow: true,
        content: [
          ['Team', 'Count'],
          ['North', '2'],
          ['South', '3'],
          ['Total', ''],
        ],
      },
      { edit: 'setTableCells', table: 'table 1', cells: 'B4', expression: '=SUM(ABOVE)' },
    ])
    const { page } = await site.as(boss, '/files/' + id + '?place=table%201%20B4', { width: 1600, height: 900 })
    const open = async () => {
      await page.getByRole('button', { name: 'Table', exact: true }).click({ timeout: 8000 })
      await page.getByRole('menuitem', { name: 'Table', exact: true }).click({ timeout: 8000 })
    }
    const selected = async (cell: string) =>
      page.getByRole('region', { name: 'Cell ' + cell, exact: true }).waitFor({ timeout: 8000 })
    const destination = () => new URL(page.url()).searchParams.get('place')
    await open()
    await selected('B4')
    const editor = page.getByLabel('Table formula', { exact: true })
    expect(await editor.inputValue()).toBe('=SUM(ABOVE)')
    await boss.edit(id, [{ edit: 'insertTableRows', table: 'table 1', before: 4, content: [['East', '7']] }])
    await selected('B5')
    const uponMove = destination()
    await until(async () => destination()?.split(' ')[2], 'B5', 8)
    expect(uponMove?.split(' ')[2]).toBe('B5')
    await page.reload()
    await open()
    await selected('B5')
    expect(await editor.inputValue()).toBe('=SUM(ABOVE)')
  } finally {
    await site.close()
  }
}, 180_000)
