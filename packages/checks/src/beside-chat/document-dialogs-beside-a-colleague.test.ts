import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { textsOf } from '../server/changed-in-office.ts'
import { idIn, type Caller } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

async function opened(page: Page, name: string) {
  await page.getByRole('button', { name: 'Insert', exact: true }).click()
  await page.getByRole('menuitem', { name, exact: true }).click()
  const dialog = page.getByRole('dialog', { name, exact: true })
  await dialog.waitFor()
  const button = (says: string) => dialog.getByRole('button', { name: says, exact: true }),
    field = (says: string) => dialog.getByLabel(says, { exact: true })
  const saved = dialog.getByRole('combobox', { name: 'Saved source', exact: true })
  return { dialog, button, field, saved }
}
async function written(site: Site, paragraphs: readonly string[]) {
  const { boss } = await site.found(),
    id = idIn(await boss.do('create', { type: 'document', title: 'Shared' }))
  await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: paragraphs.map((paragraph) => ({ paragraph })) }])
  return { boss, id }
}
const long = 'Changed by a colleague. '.repeat(300).trim()
async function rewriteFarAway(page: Page, boss: Caller, id: string): Promise<void> {
  await boss.edit(id, [{ edit: 'setText', at: 'paragraph 2', text: long }])
  await page.getByText(/^Page.*of [2-9]$/s).waitFor({ timeout: 20_000 })
}

it('W01 fills template data after a colleague changed another paragraph, and refuses with the words kept when the slot itself is gone [cap:DO-56] [cap:CMD-DOCUMENT-POPULATE]', async () => {
  const site = await Site.open()
  try {
    const { boss, id } = await written(site, ['Dear {{client}},', 'Far away.']),
      { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 }),
      first = await opened(page, 'Template data')
    await first.field('client').fill('Ada')
    await rewriteFarAway(page, boss, id)
    await until(() => first.button('Fill').isEnabled(), true, 12)
    await first.button('Fill').click({ timeout: 8_000 })
    await until(() => textsOf(boss, id), ['Dear Ada,', long], 12)
    const second = await opened(page, 'Template data')
    await second.field('client').fill('Ben')
    await boss.edit(id, [{ edit: 'setText', at: 'paragraph 1', text: 'Nobody to greet.' }])
    await until(() => second.button('Fill').isDisabled(), true, 12)
    expect(await second.field('client').inputValue()).toBe('Ben')
  } finally {
    await site.close()
  }
}, 120_000)

it('W01 merges recipients after a colleague changed another paragraph, and refuses with the rows kept when a slot is new [cap:DO-55]', async () => {
  const site = await Site.open()
  try {
    const { boss, id } = await written(site, ['Dear {{client}},', 'Far away.']),
      { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 }),
      merge = await opened(page, 'Merge recipients')
    await merge.field('Recipients').fill('client\nAda\nBen')
    await rewriteFarAway(page, boss, id)
    await until(() => merge.button('Make files').isEnabled(), true, 12)
    await merge.button('Make files').click({ timeout: 8_000 })
    await merge.dialog.getByRole('link', { name: 'Download 2 files', exact: true }).waitFor()
    await merge.field('Recipients').fill('client\nCleo')
    await until(() => merge.button('Make files').isEnabled(), true, 12)
    await boss.edit(id, [{ edit: 'setText', at: 'paragraph 1', text: 'Dear {{client}} of {{town}},' }])
    await until(() => merge.button('Make files').isDisabled(), true, 12)
    expect(await merge.field('Recipients').inputValue()).toBe('client\nCleo')
  } finally {
    await site.close()
  }
}, 120_000)

it('W01 saves a publication after a colleague changed another paragraph, and refuses with the words kept when the source changed [cap:DO-49] [cap:CMD-DOCUMENT-SET-BIBLIOGRAPHY-SOURCE]', async () => {
  const site = await Site.open()
  try {
    const { boss, id } = await written(site, ['Sales.', 'Far away.']),
      source = { edit: 'setBibliographySource', key: 'report', author: 'K. Lee', year: 2026 }
    await boss.edit(id, [{ ...source, title: 'Report', citeAt: ['paragraph 1'] }])
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 }),
      first = await opened(page, 'Publication citation')
    await first.saved.selectOption('report')
    await first.field('Publication title').fill('Final report')
    await rewriteFarAway(page, boss, id)
    await until(() => first.button('Save citation').isEnabled(), true, 12)
    await first.button('Save citation').click({ timeout: 8_000 })
    const final = ['Sales. (K. Lee, 2026)', long, 'References', 'K. Lee (2026). Final report']
    await until(() => textsOf(boss, id), final, 12)
    const second = await opened(page, 'Publication citation')
    await second.saved.selectOption('report')
    await second.field('Publication title').fill('My title')
    await boss.edit(id, [{ ...source, title: 'Their title' }])
    await until(() => second.button('Save citation').isDisabled(), true, 12)
    expect(await second.field('Publication title').inputValue()).toBe('My title')
  } finally {
    await site.close()
  }
}, 120_000)

it('P10 saves an answer in a form after a colleague filled in another field, and refuses when the same field changed [cap:DO-54] [cap:CMD-DOCUMENT-FORM]', async () => {
  const site = await Site.open()
  try {
    const { boss, id } = await written(site, ['Decision: ', 'Payment: ']),
      options = [
        { value: 'new', label: 'Waiting' },
        { value: 'ok', label: 'Approved' },
      ],
      answer = (n: number, selected: string) => boss.edit(id, [{ edit: 'control', at: 'paragraph ' + n, selected }])
    await boss.edit(
      id,
      [1, 2].map((n) => ({ edit: 'control', at: 'paragraph ' + n, options, selected: 'new' })),
    )
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 }),
      form = async () => {
        await page.getByRole('button', { name: 'Insert', exact: true }).click()
        await page.getByRole('menuitem', { name: 'Protected form', exact: true }).click()
      },
      button = (name: string) => page.getByRole('button', { name, exact: true }),
      decision = page.getByRole('combobox', { name: 'decision', exact: true }),
      payment = page.getByRole('combobox', { name: 'payment', exact: true })
    await form()
    await page.getByRole('checkbox', { name: 'Decision: Waiting', exact: true }).check()
    await page.getByRole('checkbox', { name: 'Payment: Waiting', exact: true }).check()
    await page.getByRole('textbox', { name: 'Binding 1', exact: true }).fill('decision')
    await page.getByRole('textbox', { name: 'Binding 2', exact: true }).fill('payment')
    await button('Protect form').click()
    await button('Protect form').waitFor({ state: 'hidden' })
    await form()
    await decision.selectOption({ label: 'Approved' })
    await answer(2, 'ok')
    await until(() => payment.inputValue(), 'ok', 12)
    await button('Save answers').click({ timeout: 8_000 })
    await until(() => textsOf(boss, id), ['Decision: Approved', 'Payment: Approved'], 12)
    await form()
    await decision.selectOption({ label: 'Waiting' })
    await answer(1, 'new')
    await until(() => button('Save answers').isDisabled(), true, 12)
    expect(await decision.inputValue()).toBe('new')
  } finally {
    await site.close()
  }
}, 120_000)
