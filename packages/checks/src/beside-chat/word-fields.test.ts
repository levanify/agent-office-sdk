import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { textsOf } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'
async function openFields(page: Page) {
  await page.getByRole('button', { name: 'Insert', exact: true }).click()
  await page.getByRole('menu', { name: 'Insert' }).waitFor()
  const entry = page.getByRole('menuitem', { name: 'Word fields', exact: true })
  expect(await entry.count()).toBe(1)
  await entry.click()
  const dialog = page.getByRole('dialog', { name: 'Word fields', exact: true })
  await dialog.waitFor()
  const button = (name: string) => dialog.getByRole('button', { name, exact: true })
  return { button, dialog }
}
it('W09 inserts a date, inspects its code after reload and blocks a stale refresh in the document editor [cap:DO-51] [cap:CMD-DOCUMENT-UPDATE-WORD-FIELDS]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Fields' }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Today:' }] }])
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    const first = await openFields(page)
    expect(await first.button('Refresh fields').isDisabled()).toBe(true)
    await first.button('Add date').click()
    await until(async () => /^Today:\d{4}-\d{2}-\d{2}$/.test((await textsOf(boss, id))[0] ?? ''), true)
    const saved = await textsOf(boss, id)
    await page.getByRole('toolbar', { name: 'Editing' }).getByRole('button', { name: /^Undo/ }).click()
    await until(() => textsOf(boss, id), ['Today:'])
    await page.getByRole('toolbar', { name: 'Editing' }).getByRole('button', { name: /^Redo/ }).click()
    await until(() => textsOf(boss, id), saved)
    await page.reload()
    const again = await openFields(page)
    expect(await again.dialog.innerText()).toContain('DATE \\@ "yyyy-MM-dd"')
    expect(await again.button('Refresh fields').isDisabled()).toBe(false)
    await again.button('Refresh fields').click()
    await again.dialog.waitFor({ state: 'hidden' })
    const stale = await openFields(page)
    await boss.edit(id, [{ edit: 'setParagraphStyle', at: ['paragraph 1'], style: { align: 'centre' } }])
    await until(() => stale.button('Refresh fields').isDisabled(), true)
    expect(await stale.button('Add date').isDisabled()).toBe(true)
    await stale.button('Cancel').click()
    expect(await textsOf(boss, id)).toEqual(saved)
  } finally {
    await site.close()
  }
}, 180_000)
