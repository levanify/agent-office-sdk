import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { textsOf } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'
async function openIndex(page: Page) {
  await page.getByRole('button', { name: 'Insert', exact: true }).click()
  await page.getByRole('menu', { name: 'Insert' }).waitFor()
  const entry = page.getByRole('menuitem', { name: 'Subject index', exact: true })
  expect(await entry.count()).toBe(1)
  await entry.click()
  const dialog = page.getByRole('dialog', { name: 'Subject index', exact: true })
  await dialog.waitFor()
  const button = (name: string) => dialog.getByRole('button', { name, exact: true })
  const field = (name: string) => dialog.getByRole('textbox', { name, exact: true })
  return {
    button,
    field,
    dialog,
    sort: dialog.getByRole('combobox', { name: 'Sort order', exact: true }),
    marked: dialog.getByRole('combobox', { name: 'Marked subject', exact: true }),
  }
}
it('W06 W09 adds a subject, checks the saved link, refreshes the order and undoes removal in the document editor [cap:DO-50] [cap:CMD-DOCUMENT-SET-SUBJECT-INDEX]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Subjects' }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'First' }, { paragraph: 'Second' }] },
    ])
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    const first = await openIndex(page)
    expect(await first.button('Mark subject').isDisabled()).toBe(true)
    await first.field('Subject').fill('Income')
    await first.field('Subentry').fill('Sales')
    await first.sort.selectOption('sv')
    await first.button('Mark subject').click()
    const marked = ['First', 'Second', 'Subject index', 'Income › Sales  1']
    await until(() => textsOf(boss, id), marked)
    await page.reload()
    const second = await openIndex(page)
    expect(await second.sort.inputValue()).toBe('sv')
    expect(await second.marked.innerText()).toContain('Income › Sales')
    await second.sort.selectOption('de')
    await second.button('Refresh index').click()
    await second.dialog.waitFor({ state: 'hidden' })
    const third = await openIndex(page)
    expect(await third.sort.inputValue()).toBe('de')
    await third.button('Remove mark').click()
    await until(() => textsOf(boss, id), ['First', 'Second'])
    await page.getByRole('toolbar', { name: 'Editing' }).getByRole('button', { name: /^Undo/ }).click()
    await until(() => textsOf(boss, id), marked)
    const last = await openIndex(page)
    await last.button('Remove index').click()
    await last.button('Remove index and marks').click()
    await until(() => textsOf(boss, id), ['First', 'Second'])
  } finally {
    await site.close()
  }
}, 180_000)
