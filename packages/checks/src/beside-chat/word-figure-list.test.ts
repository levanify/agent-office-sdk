import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn, numberIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W09 labels a Word table, inserts a linked list and refreshes it after the editor reopens [cap:DO-47]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Table index' }))
    await boss.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [{ paragraph: 'Report' }, { paragraph: 'Start' }, { table: { content: [['Amount']] } }],
      },
    ])
    const agent = await agentOf(boss)
    const rows = Schema.Struct({ text: Schema.Array(Schema.Struct({ text: Schema.String })) })
    const read = async () => {
      const reply = await agent.read(id, { what: 'content' })
      return {
        version: numberIn(reply),
        captions: Schema.decodeUnknownSync(rows)(reply)
          .text.filter((x) => x.text.startsWith('Table 1: Margin'))
          .map((x) => (x.text.includes('\t') ? 'linked' : 'caption'))
          .sort(),
      }
    }
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 980 })
    const limit = { timeout: 8000 }
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const open = async (menu: string, choice: string) => {
      await button(menu).click(limit)
      await page.getByRole('menuitem', { name: choice, exact: true }).click(limit)
    }
    await page.getByRole('textbox', { name: 'Document', exact: true }).waitFor(limit)
    await open('Insert', 'Caption')
    await page.getByRole('textbox', { name: 'What it says' }).fill('Margin', limit)
    await button('Add').click(limit)
    await until(read, { version: 2, captions: ['caption'] }, 8)
    await open('Insert', 'Table of contents')
    const list = page.getByRole('combobox', { name: 'List entries', exact: true })
    expect(await list.count()).toBe(1)
    await list.selectOption('Table', limit)
    const title = page.getByRole('textbox', { name: 'Title', exact: true })
    expect(await title.inputValue(limit)).toBe('List of tables')
    await button('Add').click(limit)
    const captions = ['caption', 'linked']
    await until(read, { version: 3, captions }, 8)
    await page.reload()
    await open('Layout', 'Update the table of contents')
    await until(read, { version: 4, captions }, 8)
    await page.getByRole('button', { name: /^Undo\b/ }).click(limit)
    await until(read, { version: 5, captions }, 8)
  } finally {
    await site.close()
  }
}, 180000)
