import { ownList } from '@office/server'
import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const info = Schema.Struct({
  objects: Schema.Tuple([
    Schema.Struct({
      id: Schema.String,
      text: Schema.String,
      documentNote: Schema.Struct({ label: Schema.String, placement: Schema.String, reference: Schema.String }),
    }),
  ]),
})
it('W05 edits a Word endnote in the panel, changes its printed label, then reopens and deletes it [cap:DO-45]', async () => {
  const current = await ownList()
  const site = await Site.open({
    announced: { ...current, announced: { ...current.announced, 'edit document endnote': '2026-12-23' } },
  })
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Note marker' }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Source' }] }])
    const agent = await agentOf(boss)
    const read = async () => {
      const result = await agent.send('fetch', { id, what: 'object', place: 'endnote 1' })
      if (isRefusal(result) && result.refused === 'invalid') return []
      const entry = Schema.decodeUnknownSync(info)(result).objects[0]
      return [entry.text.trim(), entry.documentNote.label, entry.documentNote.placement]
    }
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 980 })
    const limit = { timeout: 8000 }
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const menu = (name: string) => page.getByRole('menuitem', { name, exact: true })
    const box = (name: string) => page.getByRole('textbox', { name, exact: true })
    const picker = (name: string) => page.getByRole('combobox', { name, exact: true })
    await box('Document').waitFor(limit)
    await button('Insert').click(limit)
    expect(await menu('Endnote').count()).toBe(1)
    await menu('Endnote').click(limit)
    await box('New endnote').fill('Preliminary', limit)
    await button('Add endnote').click(limit)
    await until(read, ['Preliminary', 'i', 'document'], 8)
    await button('Layout').click(limit)
    await menu('Page and sections').click(limit)
    await picker('Collect endnotes').selectOption('section', limit)
    await until(read, ['Preliminary', 'i', 'section'], 8)
    await picker('Endnote format').selectOption('upperRoman', limit)
    await until(read, ['Preliminary', 'I', 'section'], 8)
    await picker('Restart endnotes').selectOption('eachSect', limit)
    const first = box('First endnote number')
    await first.fill('4', limit)
    await first.press('Enter', limit)
    await until(read, ['Preliminary', 'IV', 'section'], 8)
    await page.reload()
    await button('Review').click(limit)
    await menu('Footnotes').click(limit)
    const body = box('Endnote IV')
    await body.waitFor(limit)
    expect(await body.inputValue(limit)).toContain('Preliminary')
    await button('Endnote IV').click(limit)
    await box('Endnote').waitFor(limit)
    const entry = Schema.decodeUnknownSync(info)(await agent.send('fetch', { id, what: 'object', place: 'endnote 1' }))
      .objects[0]
    const place = () => new URL(page.url()).searchParams.get('place') ?? ''
    await until(async () => place(), 'endnote 1', 8)
    expect(
      Schema.decodeUnknownSync(info)(await agent.send('fetch', { id, what: 'object', place: place() })).objects[0].id,
    ).toBe(entry.id)
    await button('Go to mark').click(limit)
    await box('Document').waitFor(limit)
    await until(async () => place(), 'paragraph 1', 8)
    const at = Schema.decodeUnknownSync(
      Schema.Struct({ objects: Schema.Tuple([Schema.Struct({ id: Schema.String })]) }),
    )(await agent.send('fetch', { id, what: 'object', place: place() }))
    expect(at.objects[0].id).toBe(entry.documentNote.reference)
    await body.fill('Audited', limit)
    await button('Save endnote').click(limit)
    await until(read, ['Audited', 'IV', 'section'], 8)
    await button('Delete this endnote').click(limit)
    await until(read, [], 8)
    await page.getByRole('button', { name: /^Undo\b/ }).click(limit)
    await until(read, ['Audited', 'IV', 'section'], 8)
  } finally {
    await site.close()
  }
}, 180000)
