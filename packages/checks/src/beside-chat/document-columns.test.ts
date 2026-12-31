import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const Tab = Schema.Struct({ at: Schema.Finite, align: Schema.String, leader: Schema.optional(Schema.String) })
const Column = Schema.Struct({ width: Schema.Finite, after: Schema.Finite })
const Reply = Schema.Struct({
  objects: Schema.Tuple([
    Schema.Struct({
      id: Schema.String,
      documentParagraph: Schema.optional(Schema.Struct({ tabs: Schema.optional(Schema.Array(Tab)) })),
      documentSection: Schema.optional(Schema.Struct({ columns: Schema.Array(Column) })),
    }),
  ]),
})
it('W01 W04 places tab stops and gives one section columns of different widths from the panels [cap:DO-09] [cap:DO-20]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Side by side' }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Cover' }, { paragraph: 'Annex\t12' }] },
      { edit: 'setSection', section: 'all', paper: { width: 594, height: 842 }, margins: { left: 72, right: 72 } },
      { edit: 'insertBreak', kind: 'section', where: { before: 'paragraph 2' } },
    ])
    const agent = await agentOf(boss)
    const read = async (place: string) =>
      Schema.decodeUnknownSync(Reply)(await agent.read(id, { what: 'object', place })).objects[0]
    const target = (await read('paragraph 2')).id
    const tabs = async () => (await read(target)).documentParagraph?.tabs ?? []
    const columns = async (section = 2) => (await read(`Page setup of section ${section}`)).documentSection?.columns
    const { page } = await site.as(boss, '/files/' + id + '?place=' + target, { width: 1600, height: 900 })
    const show = async (panel: string, part: string) => {
      await page.getByRole('button', { name: 'Layout', exact: true }).click()
      await page.getByRole('menuitem', { name: panel, exact: true }).click()
      await page.getByRole('region', { name: part }).waitFor()
    }
    const fill = async (name: string, value: string) => {
      const field = page.getByRole('textbox', { name: new RegExp(`^${name}`) })
      await field.fill(value)
      await field.press('Enter')
    }
    await page.locator('textarea:focus').waitFor()
    await page.keyboard.press('End')
    await show('Paragraph', 'Where the text stands')
    await page.getByRole('button', { name: 'Add a tab stop' }).click({ timeout: 6000 })
    await until(tabs, [{ at: 36, align: 'left' }])
    await fill('Position', '300')
    await until(tabs, [{ at: 300, align: 'left' }])
    await page.getByRole('combobox', { name: 'Text lines up' }).selectOption('right')
    await page.getByRole('combobox', { name: 'Fill before it' }).selectOption('dot')
    await until(tabs, [{ at: 300, align: 'right', leader: 'dot' }])
    await page.getByRole('button', { name: 'Remove tab stop' }).click()
    await until(tabs, [])
    const history = page.getByRole('toolbar', { name: 'Editing' })
    await history.getByRole('button', { name: /^Undo/ }).click()
    await until(tabs, [{ at: 300, align: 'right', leader: 'dot' }])

    await show('Page and sections', 'Columns')
    await fill('How many', '2')
    await until(async () => (await columns())?.length, 2)
    await page.getByRole('checkbox', { name: 'Columns of the same width' }).uncheck()
    await fill('Space after column 1', '20')
    await fill('Width of column 1', '130')
    const wide = [
      { width: 130, after: 20 },
      { width: 300, after: 0 },
    ]
    await until(columns, wide)
    expect(await columns(1)).toEqual([{ width: 450, after: 0 }])
    await page.reload()
    await page.locator('textarea:focus').waitFor()
    await show('Page and sections', 'Columns')
    expect(await page.getByRole('textbox', { name: 'Width of column 2' }).inputValue()).toBe('300')
    await page.getByRole('checkbox', { name: 'Columns of the same width' }).check()
    await until(columns, [
      { width: 215, after: 20 },
      { width: 215, after: 0 },
    ])
  } finally {
    await site.close()
  }
}, 180_000)
