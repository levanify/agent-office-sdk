import { expect, it } from 'vitest'
import { agentOf, idIn } from '../server/test-office.ts'
import { ChatApp } from './chat-app.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('T09 U02 follows the copyable text link to a sheet name containing a quote [cap:WORK-K1]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Sales' }))
    const place = "'O''Brien & Co'!F6"
    await boss.edit(id, [
      { edit: 'renameSheet', sheet: 'Sheet1', name: "O'Brien & Co" },
      { edit: 'setCells', at: place, values: [['Actual sales']] },
    ])
    const chat = await ChatApp.connect(site, await agentOf(boss))
    try {
      const shown = await chat.show({ id, place }, { can: {}, opening: ({ content }) => ({ content }) })
      await shown.view.getByText('This chat app cannot show files here').waitFor()
      const addresses = await shown.view.locator('.chat-address').allInnerTexts()
      expect(addresses.length).toBe(1)
      const url = new URL(addresses[0] ?? '')
      expect([url.origin, url.pathname, url.searchParams.get('place')]).toEqual([site.address, '/files/' + id, place])
      await shown.context.close()
      const { page, context } = await site.as(boss, url.pathname + url.search)
      await page.getByRole('grid').waitFor()
      await until(() => page.getByLabel('Go to a cell or a name').inputValue(), 'F6')
      expect(await page.getByRole('gridcell', { selected: true }).innerText()).toBe('Actual sales')
      await context.close()
    } finally {
      await chat.close()
    }
  } finally {
    await site.close()
  }
}, 240_000)
