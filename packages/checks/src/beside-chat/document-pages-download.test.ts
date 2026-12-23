import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { pagesIn } from '../engines/read-pages.ts'
import { idIn, numberIn } from '../server/test-office.ts'
import { Site } from './site.ts'

it('U10 T14 downloads chosen document pages as a PDF and explains a page that is not there [cap:DO-72]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Report', in: shared }))
    await boss.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: ['Alpha', 'Bravo', 'Charlie'].map((name, i) => ({ paragraph: name, style: { startOnNewPage: i > 0 } })),
      },
    ])
    const before = numberIn(await boss.read(id))
    const { page, context } = await site.as(boss, '/files/' + id, { width: 1360, height: 880 })
    await page.getByRole('button', { name: 'Download', exact: true }).click()
    await page.getByRole('menuitem', { name: 'PDF', exact: true }).waitFor()
    const item = page.getByRole('menuitem', { name: 'Pages as PDF', exact: true })
    expect(await item.count()).toBe(1)
    await item.click()
    const dialog = page.getByRole('dialog', { name: 'Download pages' }),
      field = dialog.getByLabel('Pages'),
      take = dialog.getByRole('button', { name: 'Download PDF' })
    await field.fill('2-7')
    await take.click()
    await dialog.getByText('Name each page once, from 1 through 3').waitFor()
    expect(await field.inputValue()).toBe('2-7')
    await field.fill('3, 1')
    const [download] = await Promise.all([page.waitForEvent('download'), take.click()])
    expect(download.suggestedFilename()).toMatch(/\.pdf$/)
    const words = pagesIn(new Uint8Array(await readFile(await download.path()))).map((one) =>
      one.words.map((w) => w.text),
    )
    expect(words).toEqual([['Charlie'], ['Alpha']])
    await dialog.waitFor({ state: 'detached' })
    expect(numberIn(await boss.read(id))).toBe(before)
    await context.close()
  } finally {
    await site.close()
  }
}, 120000)
