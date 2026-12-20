import { expect, it } from 'vitest'
import { agentOf } from '../server/test-office.ts'
import { ChatApp } from './chat-app.ts'
import { model } from './chat-files.ts'
import { cellsOf, until } from './hands.ts'
import { Site } from './site.ts'

it('T21 retries the identical undo after the MCP host loses its result [cap:ACTION-UNDO]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found(), id = await model(boss)
    const chat = await ChatApp.connect(site, await agentOf(boss))
    try {
      const attempts: unknown[] = []
      const shown = await chat.show({ id }, { answers: async (asked, go) => {
        if (asked.name !== 'undo') return go()
        attempts.push(asked.arguments)
        const result = await go()
        return attempts.length === 1 ? { content: [] } : result
      } })
      await shown.firstPicture()
      await shown.view.getByRole('gridcell', { name: /^F6 / }).dblclick()
      const field = shown.view.getByRole('textbox', { name: 'New value for F6' })
      await field.fill('1500')
      await field.press('Enter')
      await shown.view.getByLabel('F6 1,500').waitFor()
      const undo = shown.view.getByRole('button', { name: 'Undo' })
      await undo.click()
      await shown.view.getByText('No answer came').waitFor()
      await shown.view.getByLabel('F6 1,004').waitFor()
      expect(await cellsOf(boss, id, 'Sheet1!F6')).toEqual([[1004]])
      await undo.click()
      await until(() => Promise.resolve(attempts.length), 2)
      expect(JSON.stringify(attempts[1]) === JSON.stringify(attempts[0])).toBe(true)
      await shown.view.getByText('Taken back').waitFor()
      expect(await undo.count()).toBe(0)
      expect((await boss.do('fetch', { id, what: 'history' }))['changes']).toHaveLength(3)
      expect(shown.problems).toEqual([])
      await shown.context.close()
    } finally { await chat.close() }
  } finally { await site.close() }
}, 120_000)
