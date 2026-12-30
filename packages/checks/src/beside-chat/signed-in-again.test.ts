import type { Locator } from 'playwright-core'
import { expect, it } from 'vitest'
import { agentOf, type Caller } from '../server/test-office.ts'
import { ChatApp, type Shown } from './chat-app.ts'
import { model } from './chat-files.ts'
import { cellsOf, until } from './hands.ts'
import { Site } from './site.ts'

interface Open {
  readonly boss: Caller
  readonly id: string
  readonly shown: Shown
  readonly cell: Locator
  readonly field: Locator
  readonly signsInAgain: () => void
}
async function withAnOpenFile(run: (open: Open) => Promise<void>): Promise<void> {
  const site = await Site.open()
  try {
    const { boss } = await site.found(),
      id = await model(boss),
      sessions = [await ChatApp.connect(site, await agentOf(boss)), await ChatApp.connect(site, await agentOf(boss))]
    try {
      const shown = await sessions[0]?.show(
        { id },
        { answers: async ({ name, arguments: given = {} }, go) => (await sessions[0]?.call(name, given)) ?? go() },
      )
      if (shown === undefined) throw new Error('The file did not open')
      await shown.firstPicture()
      await run({
        boss,
        id,
        shown,
        cell: shown.view.getByRole('gridcell', { name: /^F6 / }),
        field: shown.view.getByRole('textbox', { name: 'New value for F6' }),
        signsInAgain: () => {
          sessions.reverse()
        },
      })
      expect(shown.problems).toEqual([])
      await shown.context.close()
    } finally {
      for (const session of sessions) await session.close()
    }
  } finally {
    await site.close()
  }
}
const changes = async ({ boss, id, shown }: Open, at: string, value: number, says: string): Promise<void> => {
  await boss.edit(id, [{ edit: 'setCells', at: `Sheet1!${at}`, values: [[value]] }])
  await shown.view.getByLabel(`${at} ${says}`).waitFor()
}

it('T21 keeps an open file up to date and editable after the chat app signed in again [cap:CHAT-EDIT]', async () => {
  await withAnOpenFile(async (open) => {
    const { boss, id, shown, cell, field, signsInAgain } = open
    signsInAgain()
    await changes(open, 'F6', 1600, '1,600')
    await cell.dblclick()
    await field.fill('1700')
    signsInAgain()
    await field.press('Enter')
    await shown.view.getByLabel('F6 1,700').waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!F6')).toEqual([[1700]])
  })
}, 120_000)
it('T21 saves what was typed before the chat app signed in again, also when another cell changed since [cap:CHAT-EDIT]', async () => {
  await withAnOpenFile(async (open) => {
    const { boss, id, shown, cell, field, signsInAgain } = open
    await cell.dblclick()
    await field.fill('1700')
    signsInAgain()
    await changes(open, 'G6', 1300, '1,300')
    await field.press('Enter')
    await shown.view.getByLabel('F6 1,700').waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!F6:G6')).toEqual([[1700, 1300]])
  })
}, 120_000)
it('T21 asks whose number stays when the same cell changed while the chat app signed in again [cap:CHAT-EDIT]', async () => {
  await withAnOpenFile(async (open) => {
    const { boss, id, shown, cell, field, signsInAgain } = open
    await cell.dblclick()
    await field.fill('1700')
    signsInAgain()
    await changes(open, 'G6', 1300, '1,300')
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!F6', values: [[1600]] }])
    await field.press('Enter')
    await shown.view.getByRole('button', { name: 'Keep theirs' }).waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!F6')).toEqual([[1600]])
    await shown.view.getByRole('button', { name: 'Use mine' }).click()
    await until(() => cellsOf(boss, id, 'Sheet1!F6'), [[1700]])
  })
}, 120_000)
it('T21 takes a change back at the first press after the chat app signed in again [cap:ACTION-UNDO]', async () => {
  await withAnOpenFile(async ({ boss, id, shown, cell, field, signsInAgain }) => {
    await cell.dblclick()
    await field.fill('1500')
    await field.press('Enter')
    await shown.view.getByLabel('F6 1,500').waitFor()
    signsInAgain()
    await shown.view.getByRole('button', { name: 'Undo' }).click()
    await shown.view.getByText('Taken back').waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!F6')).toEqual([[1004]])
  })
}, 120_000)
