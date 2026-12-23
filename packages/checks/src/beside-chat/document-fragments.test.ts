import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { textsOf } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

async function openFragments(page: Page) {
  await page.getByRole('button', { name: 'Insert', exact: true }).click()
  await page.getByRole('menu', { name: 'Insert' }).waitFor()
  const entry = page.getByRole('menuitem', { name: 'Fragments', exact: true })
  expect(await entry.count()).toBe(1)
  await entry.click()
  const dialog = page.getByRole('dialog', { name: 'Fragments', exact: true })
  await dialog.waitFor()
  const button = (name: string) => dialog.getByRole('button', { name, exact: true }),
    field = (name: string) => dialog.getByLabel(name, { exact: true })
  return { button, dialog, field }
}
it('W01 saves a paragraph as a fragment, inserts copies with parameters after reload and undoes one in the document editor [cap:DO-53] [cap:CMD-DOCUMENT-BUILDING-BLOCK]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Letters' }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Dear {{client}},' }] }])
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    const first = await openFragments(page)
    expect(await first.button('Save fragment').isDisabled()).toBe(true)
    await first.field('New name').fill('Greeting')
    const revision = async () => (await boss.do('fetch', { id, what: 'outline' }))['revision'],
      before = await revision()
    await first.button('Save fragment').click()
    await first.dialog.waitFor({ state: 'hidden' })
    await until(async () => (await revision()) === before, false)
    await page.reload()
    const insert = async (client: string) => {
      const open = await openFragments(page)
      expect(await open.dialog.innerText()).toContain('Dear {{client}},')
      await open.field('client').fill(client)
      await open.button('Insert copy').click()
      await open.dialog.waitFor({ state: 'hidden' })
    }
    await insert('Ada')
    await until(() => textsOf(boss, id), ['Dear {{client}},', 'Dear Ada,'])
    await insert('Ben')
    await until(async () => (await textsOf(boss, id)).toSorted(), ['Dear Ada,', 'Dear Ben,', 'Dear {{client}},'])
    await page.getByRole('toolbar', { name: 'Editing' }).getByRole('button', { name: /^Undo/ }).click()
    await until(() => textsOf(boss, id), ['Dear {{client}},', 'Dear Ada,'])
    const stale = await openFragments(page)
    await boss.edit(id, [{ edit: 'setText', at: 'paragraph 2', text: 'Changed' }])
    await until(() => stale.button('Insert copy').isDisabled(), true)
    await stale.button('Cancel').click()
    const last = await openFragments(page)
    await last.button('Remove fragment').click()
    await last.dialog.waitFor({ state: 'hidden' })
    const empty = await openFragments(page)
    expect(await empty.button('Insert copy').isDisabled()).toBe(true)
    await empty.button('Cancel').click()
    expect(await textsOf(boss, id)).toEqual(['Dear {{client}},', 'Changed'])
  } finally {
    await site.close()
  }
}, 180_000)
