import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const info = Schema.Struct({
  objects: Schema.Tuple([
    Schema.Struct({
      id: Schema.String,
      lineNumbers: Schema.optional(
        Schema.Struct({
          step: Schema.Finite,
          start: Schema.Finite,
          restart: Schema.String,
          suppressed: Schema.Boolean,
        }),
      ),
    }),
  ]),
})
it('W04 enables line numbering in the annex only and excludes a paragraph after reopening [cap:DO-25]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Numbering' }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: ['Cover', 'Body', 'Aside'].map((paragraph) => ({ paragraph })) },
      { edit: 'insertBreak', kind: 'section', where: { before: 'paragraph 2' } },
    ])
    const agent = await agentOf(boss)
    const read = async (place: string) =>
      Schema.decodeUnknownSync(info)(await agent.read(id, { what: 'object', place })).objects[0]
    const target = (await read('paragraph 3')).id
    const current = async () => (await read(target)).lineNumbers
    const { page } = await site.as(boss, '/files/' + id + '?place=' + target, { width: 1600, height: 900 })
    const show = async () => {
      await page.getByRole('button', { name: 'Layout', exact: true }).click()
      await page.getByRole('menuitem', { name: 'Page and sections', exact: true }).click()
      await page.getByRole('region', { name: 'Paper' }).waitFor()
    }
    await show()
    const enable = page.getByRole('checkbox', { name: 'Show line numbers' })
    expect(await enable.count()).toBe(1)
    await enable.click()
    const first = { step: 1, start: 1, restart: 'page', suppressed: false }
    await until(current, first)
    await page.getByRole('combobox', { name: 'Restart line numbers' }).selectOption('section')
    const section = { ...first, restart: 'section' }
    await until(current, section)
    const start = page.getByRole('textbox', { name: 'First line number' })
    await start.fill('7')
    await start.press('Enter')
    await until(current, { ...section, start: 7 })
    const step = page.getByRole('textbox', { name: 'Count by' })
    await step.fill('2')
    await step.press('Enter')
    const chosen = { ...section, step: 2, start: 7 }
    await until(current, chosen)
    const exclude = page.getByRole('checkbox', { name: 'Exclude selected paragraphs' })
    await exclude.click()
    await until(current, { ...chosen, suppressed: true })
    expect((await read('paragraph 1')).lineNumbers).toBeUndefined()
    expect((await read('paragraph 2')).lineNumbers).toEqual(chosen)
    await page.reload()
    await show()
    expect(await exclude.isChecked()).toBe(true)
    expect(await start.inputValue()).toBe('7')
    expect(await step.inputValue()).toBe('2')
    await enable.click()
    await until(current, undefined)
  } finally {
    await site.close()
  }
}, 180_000)
