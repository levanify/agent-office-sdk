import { ownList } from '@office/server'
import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { textsOf } from '../server/changed-in-office.ts'
import { idIn, type Caller } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const long = 'Changed by a colleague. '.repeat(300).trim()
async function siteWithWordMarks(): Promise<Site> {
  const { announced, ...current } = await ownList()
  return Site.open({
    announced: {
      ...current,
      announced: { ...announced, 'edit document control': '2026-12-23', 'edit document bookmark': '2026-12-23' },
    },
  })
}
async function shared(site: Site, paragraphs: readonly string[]) {
  const { boss } = await site.found(),
    id = idIn(await boss.do('create', { type: 'document', title: 'Shared' }))
  await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: paragraphs.map((paragraph) => ({ paragraph })) }])
  const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
  return { boss, id, page }
}
async function opened(page: Page, item: string, name = item) {
  await page.locator('textarea:focus').waitFor()
  await page.getByRole('button', { name: 'Insert', exact: true }).click()
  await page.getByRole('menuitem', { name: item, exact: true }).click()
  const dialog = page.getByRole('dialog', { name, exact: true })
  await dialog.waitFor()
  return {
    button: (says: string) => dialog.getByRole('button', { name: says, exact: true }),
    field: (says: string) => dialog.getByRole('textbox', { name: says, exact: true }),
  }
}
const rewrite = (boss: Caller, id: string, paragraph: number, text: string) =>
  boss.edit(id, [{ edit: 'setText', at: 'paragraph ' + paragraph, text }])
async function rewriteFarAway(page: Page, boss: Caller, id: string): Promise<void> {
  await rewrite(boss, id, 2, long)
  await page.getByText(/^Page.*of [2-9]$/s).waitFor({ timeout: 20_000 })
}

it('W01 saves a choice after a colleague changed another paragraph, and refuses with the options kept when that choice changed [cap:DO-52] [cap:CMD-DOCUMENT-CONTROL]', async () => {
  const site = await siteWithWordMarks()
  try {
    const { boss, id, page } = await shared(site, ['State: ', 'Far away.']),
      first = await opened(page, 'Choice or status')
    await first.field('Label 1').fill('Awaiting review')
    await rewriteFarAway(page, boss, id)
    await until(() => first.button('Save choice').isEnabled(), true, 12)
    await first.button('Save choice').click({ timeout: 8_000 })
    await until(() => textsOf(boss, id), ['State: Awaiting review', long], 12)
    const second = await opened(page, 'Choice or status')
    await second.field('Label 1').fill('My label')
    await boss.edit(id, [{ edit: 'control', at: 'paragraph 1', selected: 'done' }])
    await until(() => second.button('Save choice').isDisabled(), true, 12)
    expect(await second.field('Label 1').inputValue()).toBe('My label')
  } finally {
    await site.close()
  }
}, 120_000)

it('W06 marks a subject after a colleague changed another paragraph, and refuses with the words kept when the marked paragraph is gone [cap:DO-50] [cap:CMD-DOCUMENT-SET-SUBJECT-INDEX]', async () => {
  const site = await siteWithWordMarks()
  try {
    const { boss, id, page } = await shared(site, ['Sales.', 'Far away.']),
      first = await opened(page, 'Subject index')
    await first.field('Subject').fill('Income')
    await rewriteFarAway(page, boss, id)
    await until(() => first.button('Mark subject').isEnabled(), true, 12)
    await first.button('Mark subject').click({ timeout: 8_000 })
    await until(async () => (await textsOf(boss, id)).slice(0, 3), ['Sales.', long, 'Subject index'], 12)
    const second = await opened(page, 'Subject index')
    await second.field('Subject').fill('Costs')
    await boss.edit(id, [{ edit: 'deleteBlocks', blocks: ['paragraph 1'] }])
    await until(() => second.button('Mark subject').isDisabled(), true, 12)
    expect(await second.field('Subject').inputValue()).toBe('Costs')
  } finally {
    await site.close()
  }
}, 120_000)

it('W01 adds a bookmark after a colleague changed another paragraph, and refuses when the words in its own paragraph moved [cap:DO-46] [cap:CMD-DOCUMENT-BOOKMARK]', async () => {
  const site = await siteWithWordMarks()
  try {
    const { boss, id, page } = await shared(site, ['Sales grew.', 'Far away.'])
    await page.locator('textarea:focus').waitFor()
    await page.keyboard.press('Shift+End')
    const first = await opened(page, 'Bookmark', 'Bookmarks')
    await first.field('Bookmark name').fill('Growth')
    await rewriteFarAway(page, boss, id)
    await until(() => first.button('Add bookmark').isEnabled(), true, 12)
    await first.button('Add bookmark').click({ timeout: 8_000 })
    await until(
      async () => JSON.stringify(await boss.read(id, { what: 'object', place: 'bookmarks' })).includes('"Growth"'),
      true,
      12,
    )
    const second = await opened(page, 'Bookmark', 'Bookmarks')
    await second.field('Bookmark name').fill('Second')
    await rewrite(boss, id, 1, 'In spring, sales grew.')
    await until(() => second.button('Add bookmark').isDisabled(), true, 12)
    expect(await second.field('Bookmark name').inputValue()).toBe('Second')
  } finally {
    await site.close()
  }
}, 120_000)
