import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { idIn, joins, listIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('U10 P05 replies as a commenter after a sentence splits and resolves and reopens that same thread [cap:DO-58]', async () => {
  const site = await Site.open()
  try {
    const team = await site.found(),
      { boss, shared } = team
    const member = await joins(site.office, team, 'casey', 'commenter')
    const id = idIn(await boss.do('create', { type: 'document', title: 'Discussion', in: shared }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Gross 48.2 before tax' }] }])
    await boss.edit(id, [{ edit: 'addComment', at: 'paragraph 1 "48.2"', text: 'Includes tax?' }])
    const inspect = async () =>
      listIn(
        await boss.read(id, { what: 'comments' }),
        'comments',
        Schema.Struct({
          id: Schema.String,
          replyTo: Schema.optional(Schema.String),
          by: Schema.String,
          open: Schema.Boolean,
          place: Schema.String,
          text: Schema.String,
        }),
      )
    const [root] = await inspect()
    if (root === undefined) throw new Error('The document is missing its initial comment')
    const { page } = await site.as(member, '/files/' + id, { width: 1440, height: 900 })
    await page.locator('.ao-doc-desk').waitFor()
    const panel = page.getByRole('complementary', { name: 'Comments' })
    const open = async () => {
      await page.getByRole('button', { name: /^Comments/ }).click()
      await panel.waitFor()
    }
    await open()
    await panel.getByRole('button', { name: 'paragraph 1 "48.2"', exact: true }).waitFor()
    await boss.edit(id, [{ edit: 'splitParagraph', at: 'paragraph 1', offset: 6 }])
    const moved = panel.getByRole('button', { name: 'paragraph 2 "48.2"', exact: true })
    await moved.waitFor()
    await moved.click()
    const reply = panel.getByRole('button', { name: 'Reply', exact: true })
    await reply.click()
    await panel.getByRole('textbox', { name: 'Reply', exact: true }).fill('Included.')
    await reply.click()
    await until(async () => (await inspect()).length, 2)
    const [first, answer] = await inspect()
    expect(first).toEqual({ ...root, place: 'paragraph 2 "48.2"' })
    expect(answer).toMatchObject({
      place: 'paragraph 2 "48.2"',
      replyTo: root.id,
      text: 'Included.',
      by: 'casey',
      open: true,
    })
    const toggle = async (name: string) => {
      await panel.getByRole('button', { name: /More for the comment/ }).click()
      await page.getByRole('menuitem', { name, exact: true }).click()
    }
    await toggle('Mark as resolved')
    await until(async () => (await inspect()).map((m) => m.open), [false, false])
    await page.reload()
    await page.locator('.ao-doc-desk').waitFor()
    await open()
    await panel.getByRole('combobox', { name: 'Which comments' }).selectOption('resolved')
    await moved.waitFor()
    expect(await reply.count()).toBe(0)
    await toggle('Open it again')
    await until(async () => (await inspect()).map((m) => m.open), [true, true])
    expect(await inspect()).toEqual([first, answer])
  } finally {
    await site.close()
  }
}, 120000)
it('U10 M01 shows a lost citation to its editor after reopening with no link to the old paragraph [cap:DO-58]', async () => {
  const site = await Site.open()
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Discussion', in: shared }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Gross 48.2 before tax' }] }])
    await boss.edit(id, [{ edit: 'addComment', at: 'paragraph 1 "48.2"', text: 'Is this net?' }])
    await boss.edit(id, [{ edit: 'setText', at: 'paragraph 1', part: { from: 6, to: 10 }, text: '' }])
    const { page } = await site.as(boss, '/files/' + id, { width: 1440, height: 900 })
    await page.locator('.ao-doc-desk').waitFor()
    const panel = page.getByRole('complementary', { name: 'Comments' })
    await page.getByRole('button', { name: /^Comments/ }).click()
    await panel.getByText('Is this net?', { exact: true }).waitFor()
    expect(await panel.getByText('The place is gone', { exact: true }).count()).toBe(1)
    expect(await panel.getByRole('button', { name: /paragraph 1/ }).count()).toBe(0)
  } finally {
    await site.close()
  }
}, 120000)
