import { expect, it } from 'vitest'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W03 aligns the active address with a locally sorted cell and its undo [cap:DO-34]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Sorted addresses' }))
    await boss.edit(id, [
      {
        edit: 'addTable',
        where: 'end',
        headingRows: 1,
        totalRow: false,
        content: [
          ['Team', 'Units'],
          ['North', '4'],
          ['South', '2'],
        ],
      },
    ])
    const bare = site.address + '/files/' + id
    const { page } = await site.as(boss, '/files/' + id + '?place=table%201%20B2', { width: 1600, height: 900 })
    const table = page.getByRole('button', { name: 'Table', exact: true })
    const selected = async (cell: string) =>
      page.getByRole('region', { name: 'Cell ' + cell, exact: true }).waitFor({ timeout: 8000 })
    const open = async (cell: string) => {
      await table.click({ timeout: 8000 })
      await page.getByRole('menuitem', { name: 'Table', exact: true }).click({ timeout: 8000 })
      await selected(cell)
    }
    const current = () => new URL(page.url()).searchParams.get('place')?.split(' ')[2]
    await open('B2')
    await page.getByRole('button', { name: 'Sort ascending', exact: true }).click()
    await selected('B3')
    const moved = current()
    await until(async () => current(), 'B3', 8)
    expect(moved).toBe('B3')
    await page.getByRole('toolbar', { name: 'Editing' }).getByRole('button', { name: /^Undo/ }).click()
    await selected('B2')
    expect(current()).toBe('B2')
    await page.reload()
    await open('B2')
    await page.goto(bare)
    await open('A1')
  } finally {
    await site.close()
  }
}, 180_000)
