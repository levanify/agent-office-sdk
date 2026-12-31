import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('W01 chooses a Word status by label, rejects duplicate values and blocks stale dialog writes [cap:DO-52]', async () => {
  const current = await ownList()
  const site = await Site.open({
    announced: { ...current, announced: { ...current.announced, 'edit document control': '2026-12-23' } },
  })
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Status approval' }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'State: ' }] }])
    const agent = await agentOf(boss)
    const result = Schema.Struct({
      objects: Schema.Array(
        Schema.Struct({
          text: Schema.String,
          documentControl: Schema.optional(Schema.Struct({ selected: Schema.String, status: Schema.Boolean })),
        }),
      ),
    })
    const read = async () => {
      const row = Schema.decodeUnknownSync(result)(await agent.read(id, { what: 'object', place: 'paragraph 1' }))
        .objects[0]
      return [row?.text, row?.documentControl?.selected ?? '', row?.documentControl?.status ?? false]
    }
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 980 })
    const limit = { timeout: 8000 }
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const box = (name: string) => page.getByRole('textbox', { name, exact: true })
    const open = async () => {
      await box('Document').waitFor(limit)
      await button('Insert').click(limit)
      const item = page.getByRole('menuitem', { name: 'Choice or status', exact: true })
      expect(await item.count()).toBe(1)
      await item.click(limit)
    }
    await open()
    await box('Value 1').fill('pending', limit)
    await box('Label 1').fill('Awaiting review', limit)
    await box('Value 2').fill('pending', limit)
    const save = button('Save choice')
    expect(await save.isDisabled(limit)).toBe(true)
    await box('Value 2').fill('ok', limit)
    await box('Label 2').fill('Approved', limit)
    await page.getByRole('checkbox', { name: 'Status list', exact: true }).check(limit)
    const selected = page.getByRole('combobox', { name: 'Selected value', exact: true })
    await selected.selectOption({ label: 'Approved' }, limit)
    await save.click(limit)
    const after = ['State: Approved', 'ok', true],
      before = ['State: Awaiting review', 'pending', true]
    await until(read, after, 8)
    await page.reload()
    await open()
    expect(await box('Value 2').inputValue(limit)).toBe('ok')
    await selected.selectOption({ label: 'Awaiting review' }, limit)
    await save.click(limit)
    await until(read, before, 8)
    await page.getByRole('button', { name: /^Undo\b/ }).click(limit)
    await until(read, after, 8)
    await open()
    await box('Label 2').fill('Local draft', limit)
    await boss.edit(id, [{ edit: 'control', at: 'paragraph 1', selected: 'pending' }])
    await page
      .getByText('The document changed. Reopen the choices to edit this paragraph.', { exact: true })
      .waitFor(limit)
    expect(await save.isDisabled(limit)).toBe(true)
    expect(await box('Label 2').inputValue(limit)).toBe('Local draft')
    await button('Cancel').click(limit)
    await until(read, before, 8)
    await open()
    await button('Keep text only').click(limit)
    await until(read, ['State: Awaiting review', '', false], 8)
  } finally {
    await site.close()
  }
}, 180000)
