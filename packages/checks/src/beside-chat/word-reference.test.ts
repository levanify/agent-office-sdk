import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn, numberIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W09 inserts a live reference to bookmarked words and follows a renamed destination after reload [cap:DO-48]', async () => {
  const current = await ownList()
  const site = await Site.open({
    announced: { ...current, announced: { ...current.announced, 'edit document bookmark': '2026-12-23' } },
  })
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Cross-reference' }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Read' }, { paragraph: 'Net sales' }] },
      { edit: 'bookmark', at: 'paragraph 2', name: 'Sales', part: { find: 'sales' } },
    ])
    const agent = await agentOf(boss)
    const result = Schema.Struct({ text: Schema.Array(Schema.Struct({ text: Schema.String })) })
    const read = async () => {
      const reply = await agent.read(id, { what: 'content' })
      return {
        version: numberIn(reply),
        text: Schema.decodeUnknownSync(result)(reply).text[0]?.text.replace('Read', ''),
      }
    }
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 980 })
    const limit = { timeout: 8000 }
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const open = async () => {
      await page.getByRole('textbox', { name: 'Document', exact: true }).waitFor(limit)
      await button('Insert').click(limit)
      await page.getByRole('menuitem', { name: 'Reference', exact: true }).click(limit)
      await page.getByText('Refer to another place', { exact: true }).waitFor(limit)
    }
    await open()
    const choice = page.getByRole('option', { name: 'Bookmark Sales', exact: true })
    expect(await choice.count()).toBe(1)
    const target = page.getByRole('combobox', { name: 'To', exact: true })
    await target.selectOption({ label: 'Bookmark Sales' }, limit)
    const show = page.getByRole('combobox', { name: 'Show', exact: true })
    expect(await show.getByRole('option').allTextContents()).toEqual(['Its words', 'Its page'])
    await show.selectOption('text', limit)
    await button('Add').click(limit)
    await until(read, { version: 2, text: 'sales' }, 8)
    await page.getByRole('button', { name: /^Undo\b/ }).click(limit)
    await until(read, { version: 3, text: '' }, 8)
    await page.getByRole('button', { name: /^Redo\b/ }).click(limit)
    await until(read, { version: 4, text: 'sales' }, 8)
    await boss.edit(id, [{ edit: 'bookmark', name: 'Sales', rename: 'Turnover' }])
    await page.reload()
    await open()
    expect(await choice.count()).toBe(0)
    expect(await target.getByRole('option').allTextContents()).toEqual(['Bookmark Turnover'])
    expect(await read()).toEqual({ version: 5, text: 'sales' })
  } finally {
    await site.close()
  }
}, 180000)
