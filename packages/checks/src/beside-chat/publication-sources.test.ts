import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { textsOf } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

async function publication(page: Page) {
  await page.getByRole('button', { name: 'Insert', exact: true }).click()
  await page.getByRole('menuitem', { name: 'Publication citation', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: 'Publication citation' })
  await dialog.waitFor()
  const saved = dialog.getByRole('combobox', { name: 'Saved source', exact: true })
  expect(await saved.count()).toBe(1)
  await saved.selectOption('report')
  const field = (name: string) => dialog.getByRole('textbox', { name, exact: true })
  const button = (name: string) => dialog.getByRole('button', { name, exact: true })
  return { field, button, dialog }
}

it('W01 L05 browses saved sources, updates a title and confirms the scope of removal before undo [cap:DO-49] [cap:CMD-DOCUMENT-SET-BIBLIOGRAPHY-SOURCE]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Sources' }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Sales.' }, { paragraph: 'Costs.' }] },
    ])
    const edit = 'setBibliographySource',
      url = 'https://example.org/report'
    await boss.edit(id, [
      {
        edit,
        key: 'report',
        title: 'Report',
        author: 'K. Lee',
        year: 2026,
        url,
        citeAt: ['paragraph 1', 'paragraph 2'],
      },
      { edit, key: 'audit', title: 'Audit', author: 'A. Ng', year: 2025, style: 'key', citeAt: ['paragraph 1'] },
    ])
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    const first = await publication(page)
    expect(await first.field('Author').inputValue()).toBe('K. Lee')
    expect(await first.field('Year').inputValue()).toBe('2026')
    expect(await first.field('Web address').inputValue()).toBe(url)
    expect(await first.field('Publication title').inputValue()).toBe('Report')
    await first.field('Publication title').fill('Final report')
    await first.button('Save citation').click()
    const audit = '[audit] A. Ng (2025). Audit'
    const updated = [
      'Sales. (K. Lee, 2026) [audit]',
      'Costs. (K. Lee, 2026)',
      'References',
      'K. Lee (2026). Final report. ' + url,
      audit,
    ]
    await until(() => textsOf(boss, id), updated)
    await page.reload()
    const again = await publication(page)
    expect(await again.field('Publication title').inputValue()).toBe('Final report')
    await again.button('Remove source').click()
    expect(await again.dialog.innerText()).toContain('2 citations')
    await again.button('Keep source').click()
    expect(await textsOf(boss, id)).toEqual(updated)
    await again.button('Remove source').click()
    await again.button('Remove source and citations').click()
    await until(() => textsOf(boss, id), ['Sales. [audit]', 'Costs.', 'References', audit])
    await page.getByRole('toolbar', { name: 'Editing' }).getByRole('button', { name: /^Undo/ }).click()
    await until(() => textsOf(boss, id), updated)
  } finally {
    await site.close()
  }
}, 180_000)
