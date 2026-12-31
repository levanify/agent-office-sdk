import { expect, it } from 'vitest'
import { agentOf } from '../server/test-office.ts'
import { ChatApp } from './chat-app.ts'
import { model } from './chat-files.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('T23 takes a question typed straight after asking, and sends it with Enter [cap:CHAT-EDIT]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found(),
      id = await model(boss),
      chat = await ChatApp.connect(site, await agentOf(boss))
    try {
      const shown = await chat.show({ id })
      await shown.firstPicture()
      await shown.view.getByRole('gridcell', { name: /^F8 / }).click()
      await shown.view.getByRole('button', { name: 'Ask about F8' }).click()
      await shown.page.keyboard.type('Why is this so high?')
      await shown.page.keyboard.press('Enter')
      await until(() => Promise.resolve(shown.written), [`Why is this so high?\n\n(File ${id}, place "Sheet1!F8")`], 5)
      expect(shown.problems).toEqual([])
      await shown.context.close()
    } finally {
      await chat.close()
    }
  } finally {
    await site.close()
  }
}, 120_000)
