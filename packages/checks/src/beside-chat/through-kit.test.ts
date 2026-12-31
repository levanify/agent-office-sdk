import { expect, it } from 'vitest'
import { agentOf } from '../server/test-office.ts'
import { ChatApp } from './chat-app.ts'
import { model } from './chat-files.ts'
import { cellsOf, until } from './hands.ts'
import { Site } from './site.ts'

it.each([undefined, 'office__'])(
  'T23 looks, changes a number and takes it back from a panel whose tools are called with the prefix %s [cap:CHAT-EDIT]',
  async (toolsAre) => {
    const site = await Site.open()
    try {
      const { boss } = await site.found(),
        id = await model(boss),
        app = await ChatApp.connect(site, await agentOf(boss)),
        prefix = toolsAre ?? ''
      try {
        const shown = await app.show(
          { id },
          {
            ...(toolsAre === undefined ? {} : { toolsAre }),
            answers: ({ name, arguments: given = {} }) =>
              name.startsWith(prefix)
                ? app.call(name.slice(prefix.length), given)
                : Promise.reject(new Error(`There is no tool called ${name}`)),
          },
        )
        await shown.firstPicture()
        await shown.view.getByRole('gridcell', { name: /^F6 / }).dblclick()
        const field = shown.view.getByRole('textbox', { name: 'New value for F6' })
        await field.fill('1700')
        await field.press('Enter')
        await until(() => cellsOf(boss, id, 'Sheet1!F6'), [[1700]])
        await shown.view.getByRole('button', { name: 'Undo' }).click()
        await until(async () => JSON.stringify(await cellsOf(boss, id, 'Sheet1!F6')) === '[[1700]]', false)
        expect([...new Set(shown.calls.map(({ name }) => name))].sort()).toEqual(
          ['edit', 'fetch', 'undo'].map((name) => prefix + name),
        )
        expect(shown.problems).toEqual([])
        await shown.context.close()
      } finally {
        await app.close()
      }
    } finally {
      await site.close()
    }
  },
  120_000,
)
