import { expect, it } from 'vitest'
import { agentOf } from '../server/test-office.ts'
import { ChatApp } from './chat-app.ts'
import { model } from './chat-files.ts'
import { cellsOf, until } from './hands.ts'
import { Site } from './site.ts'

it('T21 keeps an open file up to date and editable after the chat app signed in again [cap:CHAT-EDIT]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found(),
      id = await model(boss)
    const before = await ChatApp.connect(site, await agentOf(boss)),
      after = await ChatApp.connect(site, await agentOf(boss))
    try {
      let now = before
      const shown = await before.show(
        { id },
        { answers: async ({ name, arguments: given = {} }) => await now.call(name, given) },
      )
      await shown.firstPicture()
      const cell = shown.view.getByRole('gridcell', { name: /^F6 / }),
        field = shown.view.getByRole('textbox', { name: 'New value for F6' })
      now = after
      await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!F6', values: [[1600]] }])
      await shown.view.getByLabel('F6 1,600').waitFor()
      await cell.dblclick()
      await field.fill('1700')
      now = before
      await field.press('Enter')
      await shown.view.getByLabel('F6 1,700').waitFor()
      await until(() => cellsOf(boss, id, 'Sheet1!F6'), [[1700]])
      expect(shown.problems).toEqual([])
      await shown.context.close()
    } finally {
      await before.close()
      await after.close()
    }
  } finally {
    await site.close()
  }
}, 120_000)
