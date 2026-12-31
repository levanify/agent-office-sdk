import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const info = Schema.Struct({
  objects: Schema.Tuple([
    Schema.Struct({ text: Schema.String, documentNote: Schema.Struct({ label: Schema.String }) }),
  ]),
})
it('W05 edits a Word footnote in the panel, changes its printed label, then reopens and deletes it [cap:DO-44]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Note marker' }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Source' }] }])
    const agent = await agentOf(boss)
    const read = async () => {
      const result = await agent.send('fetch', { id, what: 'object', place: 'footnote 1' })
      if (isRefusal(result) && result.refused === 'invalid') return []
      const entry = Schema.decodeUnknownSync(info)(result).objects[0]
      return [entry.text.trim(), entry.documentNote.label]
    }
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 980 })
    const limit = { timeout: 8000 }
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const menu = (name: string) => page.getByRole('menuitem', { name, exact: true })
    const box = (name: string) => page.getByRole('textbox', { name, exact: true })
    const picker = (name: string) => page.getByRole('combobox', { name, exact: true })
    await button('Insert').click(limit)
    await page.getByRole('menuitem', { name: /^Footnote\s*(?:⌘⌥F|Ctrl\+Alt\+F)$/ }).click(limit)
    await box('What it says').fill('Preliminary', limit)
    await button('Add').click(limit)
    await until(read, ['Preliminary', '1'], 8)
    await button('Layout').click(limit)
    await menu('Page and sections').click(limit)
    await picker('Footnote format').selectOption('upperRoman', limit)
    await until(read, ['Preliminary', 'I'], 8)
    await picker('Restart footnotes').selectOption('eachSect', limit)
    const first = box('First footnote number')
    await first.fill('4', limit)
    await first.press('Enter', limit)
    await until(read, ['Preliminary', 'IV'], 8)
    await page.reload()
    await button('Review').click(limit)
    await menu('Footnotes').click(limit)
    const body = box('Footnote IV')
    await body.waitFor(limit)
    expect(await body.inputValue(limit)).toContain('Preliminary')
    await body.fill('Audited', limit)
    await button('Save').click(limit)
    await until(read, ['Audited', 'IV'], 8)
    await button('Delete this footnote').click(limit)
    await until(read, [], 8)
    await page.getByRole('button', { name: /^Undo\b/ }).click(limit)
    await until(read, ['Audited', 'IV'], 8)
  } finally {
    await site.close()
  }
}, 180000)
