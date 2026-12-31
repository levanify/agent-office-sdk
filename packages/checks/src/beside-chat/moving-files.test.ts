import type { Locator, Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { idIn, listIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const files = ['Board update', 'Budget', 'Letter', 'Plan', 'Small model']
const folders = ['Client A', 'Client B']
const Placed = giving({ title: Schema.String })
const Changed = giving({ change: Schema.String })
const button = (page: Page | Locator, name: string) => page.getByRole('button', { name, exact: true })

it('U10 moves five files into a folder for each client by menu, by choosing several and by dragging, and one undo puts each back [cap:WORK-K3]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const into = new Map<string, string>()
    for (const name of folders)
      into.set(name, idIn(await boss.do('create', { type: 'folder', title: name, in: shared })))
    for (const title of files) await boss.do('create', { type: 'document', title, in: shared })
    const inside = async (name: string) =>
      listIn(await boss.do('fetch', { id: into.get(name) ?? shared, what: 'items' }), 'items', Placed)
        .map(({ title }) => title)
        .filter((title) => files.includes(title))
        .toSorted()
    const { page, problems } = await site.as(boss, '/folders/' + shared, { width: 1440, height: 900 })
    const list = page.locator('.ao-files')
    const row = (name: string) => button(list, name)
    const message = (says: string) => page.getByRole('status').getByRole('listitem').filter({ hasText: says })
    const undo = async (says: string) => {
      await message(says).waitFor({ timeout: 10_000 })
      const back = button(message(says), 'Undo')
      expect(await back.count()).toBe(1)
      await back.click()
      await message('Took back: ').last().waitFor({ timeout: 10_000 })
      await until(() => inside('here'), files, 10)
      for (const title of files) await row(title).waitFor({ timeout: 10_000 })
    }
    const choose = async (titles: readonly string[]) => {
      for (const title of titles) await list.getByRole('checkbox', { name: 'Choose ' + title, exact: true }).check()
    }
    const goes = async (to: string) => {
      const dialog = page.getByRole('dialog')
      await button(dialog, to).click()
      await button(dialog, `Move to "${to}"`).click()
    }
    await row('Small model').waitFor()

    await row('Board update').hover()
    await button(list, 'More for Board update').click()
    await page.getByRole('menuitem', { name: 'Move', exact: true }).click()
    await goes('Client A')
    await until(() => inside('Client A'), ['Board update'], 10)
    await undo('Moved "Board update" to "Client A"')

    await choose(['Budget', 'Letter', 'Plan'])
    await button(list, 'Move').click()
    await goes('Client A')
    await until(() => inside('Client A'), ['Budget', 'Letter', 'Plan'], 10)
    await undo('Moved 3 items to "Client A"')
    await button(list, 'Choose none').click()

    await row('Small model').dragTo(row('Client B'))
    await until(() => inside('Client B'), ['Small model'], 10)
    await undo('Moved "Small model" to "Client B"')

    await choose(['Board update', 'Small model'])
    await row('Board update').dragTo(row('Client B'))
    await until(() => inside('Client B'), ['Board update', 'Small model'], 10)
    await undo('Moved 2 items to "Client B"')
    await button(list, 'Choose none').click()

    await choose(files)
    await button(list, 'Move to the bin').click()
    await button(page.getByRole('dialog'), 'Yes, go ahead').click()
    await until(() => inside('here'), [], 10)
    await undo('Moved 5 items to the bin')

    const answered = page.waitForResponse((reply) => reply.url().endsWith('/v1/edit'))
    await row('Plan').dragTo(row('Client A'))
    const { change } = Schema.decodeUnknownSync(Changed)(await (await answered).json())
    await message('Moved "Plan" to "Client A"').waitFor()
    await boss.do('undo', { of: [change], changeId: boss.changeId() })
    await button(message('Moved "Plan" to "Client A"'), 'Undo').click()
    await message('was taken back already').waitFor({ timeout: 10_000 })
    expect(problems.filter((problem) => !problem.includes('Failed to load resource'))).toEqual([])
  } finally {
    await site.close()
  }
}, 240_000)
