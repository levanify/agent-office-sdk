import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { textsOf } from '../server/changed-in-office.ts'
import { idIn, joins, type Caller } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const placeOf = async (who: Caller, id: string) =>
  Schema.decodeUnknownSync(Schema.Struct({ objects: Schema.Tuple([Schema.Struct({ id: Schema.String })]) }))(
    await who.read(id, { what: 'object', place: 'paragraph 1' }),
  ).objects[0].id
const review = async (page: Page, item: string) => {
  await page.getByRole('button', { name: 'Review', exact: true }).click()
  await page.getByRole('menuitem', { name: new RegExp(`^${item}`) }).click()
}
const Outline = Schema.Struct({ outline: Schema.Array(Schema.Struct({ title: Schema.String })) })
const Comments = Schema.Struct({ comments: Schema.Array(Schema.Struct({ by: Schema.String, text: Schema.String })) })
const tracked = async (who: Caller, id: string) =>
  Schema.decodeUnknownSync(Outline)(await who.read(id, { what: 'outline' })).outline.filter((one) =>
    one.title.startsWith('Tracked: '),
  ).length

it('W07 suggests a replacement, lets another editor refuse one change and accept the rest [cap:DO-60]', async () => {
  const site = await Site.open()
  try {
    const team = await site.found()
    const { boss } = team
    const author = await joins(site.office, team, 'author', 'editor')
    const id = idIn(await boss.do('create', { type: 'document', title: 'Suggestions', in: team.shared }))
    const blocks = ['Four units sold', 'Closing line'].map((paragraph) => ({ paragraph }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks }])
    const address = `/files/${id}?place=${await placeOf(boss, id)}`
    const view = { width: 1600, height: 900 }
    const { page } = await site.as(author, address, view)
    await page.locator('textarea:focus').waitFor()
    await page.keyboard.press('Home')
    for (let i = 0; i < 4; i++) await page.keyboard.press('Shift+ArrowRight')
    await review(page, 'Tracked changes')
    await page.getByRole('textbox', { name: 'Replacement text' }).fill('Five')
    await page.getByRole('button', { name: 'Suggest replacement' }).click()
    await page.getByText('2 tracked changes').waitFor()
    await until(() => textsOf(boss, id), ['Five units sold', 'Closing line'])

    const { page: other } = await site.as(boss, address, view)
    await other.locator('textarea:focus').waitFor()
    await review(other, 'Tracked changes')
    await other.getByText('2 tracked changes').waitFor()
    await other.getByRole('button', { name: 'Refuse all' }).click()
    await until(() => textsOf(boss, id), ['Four units sold', 'Closing line'])
    expect(await tracked(boss, id)).toBe(0)
    const bar = other.getByRole('toolbar', { name: 'Editing' })
    await bar.getByRole('button', { name: /^Undo/ }).click()
    await until(() => tracked(boss, id), 2)
    await other.getByRole('button', { name: 'Accept', exact: true }).first().click()
    await until(() => tracked(boss, id), 1)
    await other.getByRole('button', { name: 'Accept all' }).click()
    await until(() => tracked(boss, id), 0)
    expect(await textsOf(boss, id)).toEqual(['Five units sold', 'Closing line'])
    await page.getByText('No tracked changes in this document').waitFor()
  } finally {
    await site.close()
  }
}, 180_000)
it('P05 lets a commenter discuss and a reader only read the same document in the editor [cap:DO-64]', async () => {
  const site = await Site.open()
  try {
    const team = await site.found()
    const { boss } = team
    const reviewer = await joins(site.office, team, 'reviewer', 'commenter')
    const reader = await joins(site.office, team, 'reader', 'viewer')
    const id = idIn(await boss.do('create', { type: 'document', title: 'Roles', in: team.shared }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Settled words' }] }])
    const address = `/files/${id}?place=${await placeOf(boss, id)}`
    const locked = async (page: Page) => {
      await page.getByRole('button', { name: 'Review', exact: true }).waitFor()
      expect(await page.getByRole('button', { name: 'Insert', exact: true }).count()).toBe(0)
      expect(await page.getByRole('button', { name: 'Layout', exact: true }).count()).toBe(0)
      expect(await page.getByRole('button', { name: /^Bold/ }).count()).toBe(0)
      await page.keyboard.type('Changed ')
      await review(page, 'Tracked changes')
      await page.getByText('No tracked changes in this document').waitFor()
      expect(await page.getByRole('textbox', { name: 'Text to insert' }).count()).toBe(0)
    }
    const view = { width: 1600, height: 900 }
    const { page } = await site.as(reviewer, address, view)
    await locked(page)
    await review(page, 'Comment')
    await page.getByRole('textbox', { name: 'Write a comment' }).fill('Is this final?')
    await page.getByRole('button', { name: 'Comment', exact: true }).last().click()
    const comments = async () =>
      Schema.decodeUnknownSync(Comments)(await boss.read(id, { what: 'comments' })).comments.map((c) => [c.by, c.text])
    await until(comments, [['reviewer', 'Is this final?']])
    const { page: watching } = await site.as(reader, address, view)
    await locked(watching)
    expect(await textsOf(boss, id)).toEqual(['Settled words'])
    expect(await comments()).toHaveLength(1)
  } finally {
    await site.close()
  }
}, 180_000)
