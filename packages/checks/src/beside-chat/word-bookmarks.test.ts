import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const marks = Schema.Struct({
  objects: Schema.Array(
    Schema.Struct({
      bookmark: Schema.Struct({
        name: Schema.String,
        missing: Schema.Boolean,
        links: Schema.Array(Schema.Struct({ block: Schema.String })),
      }),
    }),
  ),
})
it('W09 creates, renames and follows a bookmark after moving its target, then reports a deleted destination [cap:DO-46]', async () => {
  const current = await ownList()
  const site = await Site.open({
    announced: { ...current, announced: { ...current.announced, 'edit document bookmark': '2026-12-23' } },
  })
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Follow the link' }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: ['Read', 'Other', 'Forecast'].map((paragraph) => ({ paragraph })) },
    ])
    const agent = await agentOf(boss)
    const read = async () =>
      Schema.decodeUnknownSync(marks)(
        await agent.send('fetch', { id, what: 'object', place: 'bookmarks' }),
      ).objects.map(({ bookmark: m }) => [m.name, m.missing, m.links.length])
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 980 })
    const limit = { timeout: 8000 }
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const open = async () => {
      await button('Insert').click(limit)
      const item = page.getByRole('menuitem', { name: 'Bookmark', exact: true })
      expect(await item.count()).toBe(1)
      await item.click(limit)
    }
    const box = page.getByRole('textbox', { name: 'Bookmark name', exact: true })
    const destination = () => Promise.resolve(new URL(page.url()).searchParams.get('place'))
    await page.getByRole('textbox', { name: 'Document', exact: true }).waitFor(limit)
    await open()
    await box.fill('Revenue', limit)
    await button('Add bookmark').click(limit)
    await until(read, [['Revenue', false, 0]], 8)
    await boss.edit(id, [{ edit: 'setHyperlink', at: 'paragraph 3', to: 'bookmark Revenue' }])
    await until(read, [['Revenue', false, 1]], 8)
    await page.reload()
    await open()
    await button('Edit Revenue').click(limit)
    await box.fill('Sales', limit)
    await button('Rename bookmark').click(limit)
    await until(read, [['Sales', false, 1]], 8)
    await boss.edit(id, [{ edit: 'moveBlocks', blocks: ['paragraph 1'], where: 'end' }])
    await page.reload()
    await open()
    await button('Go to Sales').click(limit)
    await until(destination, 'paragraph 3', 8)
    await open()
    await button('Edit Sales').click(limit)
    await button('Remove bookmark').click(limit)
    await until(read, [['Sales', true, 1]], 8)
    await open()
    await page.getByText('Missing destination Sales', { exact: true }).waitFor(limit)
    await button('Done').click(limit)
    await page.getByRole('button', { name: /^Undo\b/ }).click(limit)
    await until(read, [['Sales', false, 1]], 8)
  } finally {
    await site.close()
  }
}, 180000)
