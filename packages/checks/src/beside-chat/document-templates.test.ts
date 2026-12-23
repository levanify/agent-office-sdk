import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { textsOf } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

async function openData(page: Page) {
  await page.getByRole('button', { name: 'Insert', exact: true }).click()
  await page.getByRole('menu', { name: 'Insert' }).waitFor()
  const entry = page.getByRole('menuitem', { name: 'Template data', exact: true })
  expect(await entry.count()).toBe(1)
  await entry.click()
  const dialog = page.getByRole('dialog', { name: 'Template data', exact: true })
  await dialog.waitFor()
  const button = (name: string) => dialog.getByRole('button', { name, exact: true }),
    field = (name: string) => dialog.getByLabel(name, { exact: true })
  return { button, dialog, field }
}
it('W01 fills template slots in the document editor, reads them again after reload and undoes the fill [cap:DO-56] [cap:CMD-DOCUMENT-POPULATE]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Invoice' }))
    const blocks = [
      'Dear {{client}},',
      'Pay {{total:number:0.00}} by {{due:date}}. {{note?}}',
      '{{#items}}',
      '{{name}}',
      '{{/items}}',
    ].map((paragraph) => ({ paragraph }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks }])
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    const first = await openData(page)
    expect(await first.dialog.innerText()).toContain('items')
    expect(await first.button('Fill').isDisabled()).toBe(true)
    await first.field('client').fill('Ada')
    await first.field('total (number)').fill('about 12')
    expect(await first.button('Fill').isDisabled()).toBe(true)
    await first.field('total (number)').fill('12.5')
    await first.field('due (date)').fill('2026-12-31')
    await first.button('Fill').click()
    await first.dialog.waitFor({ state: 'hidden' })
    const filled = ['Dear Ada,', 'Pay 12.50 by 31 December 2026. {{note?}}', '{{#items}}', '{{name}}', '{{/items}}']
    await until(() => textsOf(boss, id), filled)
    await boss.edit(id, [{ edit: 'populate', values: { items: [{ name: 'Desk' }, { name: 'Lamp' }] } }])
    await page.reload()
    const again = await openData(page)
    expect(await again.field('client').inputValue()).toBe('Ada')
    expect(await again.dialog.innerText()).toMatch(/items.*2 rows/)
    await again.field('client').fill('Ben')
    await again.button('Fill').click()
    await again.dialog.waitFor({ state: 'hidden' })
    const next = ['Dear Ben,', 'Pay 12.50 by 31 December 2026. {{note?}}', 'Desk', 'Lamp']
    await until(() => textsOf(boss, id), next)
    await page.getByRole('toolbar', { name: 'Editing' }).getByRole('button', { name: /^Undo/ }).click()
    await until(() => textsOf(boss, id), ['Dear Ada,', ...next.slice(1)])
    const stale = await openData(page)
    await boss.edit(id, [{ edit: 'setText', at: 'paragraph 3', text: 'Changed' }])
    await stale.field('client').fill('Zed')
    await until(() => stale.button('Fill').isDisabled(), true)
    await stale.button('Cancel').click()
  } finally {
    await site.close()
  }
}, 180_000)
