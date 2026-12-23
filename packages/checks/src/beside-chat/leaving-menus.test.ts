import { expect, it } from 'vitest'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('U10 closes an open toolbar menu with Escape in a sheet, a document and a deck [cap:WORK-K2]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const left: string[] = []
    for (const type of ['spreadsheet', 'document', 'deck']) {
      const file = idIn(await boss.do('create', { type, title: 'Plan', in: shared }))
      const { page, context, problems } = await site.as(boss, '/files/' + file, { width: 1440, height: 900 })
      const insert = page.getByRole('toolbar').first().locator('button[popovertarget]:enabled').last()
      const open = () => page.locator('[popover]:popover-open').count()
      await insert.click({ timeout: 60_000 })
      await until(open, 1, 10)
      await page.keyboard.press('Escape')
      await page.waitForTimeout(300)
      if ((await open()) > 0) left.push(type)
      expect(problems).toEqual([])
      await context.close()
    }
    expect(left).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
