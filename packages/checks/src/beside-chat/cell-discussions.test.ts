import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { sheetWith } from '../server/changed-in-office.ts'
import { joins, listIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('U10 P05 replies as a commenter after a row moves and resolves and reopens that same thread [cap:SH-64]', async () => {
  const site = await Site.open()
  try {
    const team = await site.found(),
      { boss, shared } = team
    const member = await joins(site.office, team, 'casey', 'commenter')
    const id = await sheetWith(
      boss,
      'Review costs',
      [
        ['Item', 'Spend'],
        ['Rent', 40],
      ],
      shared,
    )
    await boss.edit(id, [{ edit: 'addComment', at: 'Sheet1!B2', text: 'Includes tax?' }])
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
    if (root === undefined) throw new Error('The workbook is missing its initial comment')
    const { page } = await site.as(member, '/files/' + id, { width: 1440, height: 900 })
    await page.getByRole('grid').waitFor()
    const panel = page.getByRole('complementary', { name: 'Comments' })
    const open = async () => {
      await page.getByRole('button', { name: /^Comments/ }).click()
      await panel.waitFor()
    }
    await open()
    await panel.getByRole('button', { name: 'Sheet1!B2', exact: true }).waitFor()
    await boss.edit(id, [{ edit: 'insertRows', before: 'Sheet1!2', count: 2 }])
    const moved = panel.getByRole('button', { name: 'Sheet1!B4', exact: true })
    await moved.waitFor()
    await moved.click()
    await until(() => page.getByLabel('Go to a cell or a name').inputValue(), 'B4')
    const reply = panel.getByRole('button', { name: 'Reply', exact: true })
    await reply.click()
    await panel.getByRole('textbox', { name: 'Reply', exact: true }).fill('Included.')
    await reply.click()
    await until(async () => (await inspect()).length, 2)
    const [first, answer] = await inspect()
    expect(first).toEqual({ ...root, place: 'Sheet1!B4' })
    expect(answer).toMatchObject({ place: 'Sheet1!B4', replyTo: root.id, text: 'Included.', by: 'casey', open: true })
    const toggle = async (name: string) => {
      await panel.getByRole('button', { name: /More for the comment/ }).click()
      await page.getByRole('menuitem', { name, exact: true }).click()
    }
    await toggle('Mark as resolved')
    await until(async () => (await inspect()).map((m) => m.open), [false, false])
    await page.reload()
    await page.getByRole('grid').waitFor()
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
