import { expect, it } from 'vitest'
import { idIn } from '../server/test-office.ts'
import { tabs, toCell, until } from './hands.ts'
import { Site } from './site.ts'

it('W03 keeps a visible worksheet link intact while a background table selection moves [cap:DO-35]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const doc = idIn(await boss.do('create', { type: 'document', title: 'Detailed sales' }))
    const sheet = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Summary' }))
    await boss.edit(doc, [
      {
        edit: 'addTable',
        where: 'end',
        headingRows: 1,
        totalRow: true,
        content: [
          ['Team', 'Units'],
          ['North', '4'],
          ['Total', ''],
        ],
      },
      { edit: 'setTableCells', table: 'table 1', cells: 'B3', expression: '=SUM(ABOVE)' },
    ])
    const { page } = await site.as(boss, '/files/' + doc + '?place=table%201%20B3', { width: 1600, height: 900 })
    await page.getByRole('button', { name: 'Table', exact: true }).waitFor({ timeout: 8000 })
    await page.getByRole('button', { name: 'My files', exact: true }).click()
    await page.getByRole('main').getByRole('button', { name: 'Summary', exact: true }).click()
    await page.getByRole('grid').waitFor({ timeout: 8000 })
    await toCell(page, 'D4')
    await until(async () => new URL(page.url()).searchParams.get('place'), 'Sheet1!D4', 8)
    const writes: string[] = []
    page.on('framenavigated', (frame) => {
      if (frame === page.mainFrame()) writes.push(frame.url())
    })
    await boss.edit(doc, [{ edit: 'insertTableRows', table: 'table 1', before: 3, content: [['South', '9']] }])
    await until(() => tabs(page), ['Detailed sales (changed)', 'Summary'], 10)
    const active = new URL(page.url())
    expect(active.pathname).toBe('/files/' + sheet)
    expect(active.searchParams.get('place')).toBe('Sheet1!D4')
    expect(writes).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
