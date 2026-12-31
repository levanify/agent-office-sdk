import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { textsOf } from '../server/changed-in-office.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const Reply = Schema.Struct({
  objects: Schema.Tuple([
    Schema.Struct({
      id: Schema.String,
      documentParagraph: giving({ lines: Schema.optional(Schema.Record(Schema.String, Schema.Unknown)) }),
      lineNumbers: Schema.optional(Schema.Record(Schema.String, Schema.Unknown)),
    }),
  ]),
})
const words = ['Before it', 'Framed words', 'After it']

it('W01 W04 W05 frames one paragraph, keeps it whole over pages and numbers its lines from the panels [cap:DO-05] [cap:DO-22] [cap:DO-25]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'House rules' }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: words.map((paragraph) => ({ paragraph })) }])
    const agent = await agentOf(boss)
    const read = async (place: string) =>
      Schema.decodeUnknownSync(Reply)(await agent.read(id, { what: 'object', place })).objects[0]
    const target = (await read('paragraph 2')).id,
      beside = [(await read('paragraph 1')).id, (await read('paragraph 3')).id],
      untouched = await Promise.all(beside.map(async (at) => (await read(at)).documentParagraph))
    const { page, problems } = await site.as(boss, `/files/${id}?place=${target}`, { width: 1600, height: 900 })
    const show = async (panel: string) => {
      await page.getByRole('button', { name: 'Layout', exact: true }).click()
      await page.getByRole('menuitem', { name: panel, exact: true }).click()
    }
    const history = page.getByRole('toolbar', { name: 'Editing' })
    const frame = async () => {
      const { fill, lines } = (await read(target)).documentParagraph
      return [fill ?? null, Object.keys(lines ?? {})]
    }
    const rules = async () => {
      const { widowControl, keepWithNext, keepLinesTogether, startOnNewPage } = (await read(target)).documentParagraph
      return { widowControl, keepWithNext, keepLinesTogether, startOnNewPage }
    }
    await page.locator('textarea:focus').waitFor()
    await show('Paragraph')
    await page.getByRole('button', { name: 'Line above' }).click()
    await page.getByRole('button', { name: 'Line below' }).click()
    await page.getByRole('button', { name: 'Background of the paragraph' }).click()
    await page.getByRole('button', { name: '#fdf7d9' }).click()
    await until(frame, ['#FDF7D9', ['above', 'below']])
    await history.getByRole('button', { name: /^Undo/ }).click()
    await until(frame, [null, ['above', 'below']])
    await history.getByRole('button', { name: /^Redo/ }).click()
    await until(frame, ['#FDF7D9', ['above', 'below']])

    await page.getByRole('checkbox', { name: 'Prevent single lines at page breaks' }).click()
    await page.getByRole('checkbox', { name: 'Keep with the next paragraph' }).click()
    await page.getByRole('checkbox', { name: 'Keep its lines together' }).click()
    await page.getByRole('checkbox', { name: 'Begin on a new page' }).click()
    const kept = { widowControl: false, keepWithNext: true, keepLinesTogether: true, startOnNewPage: true }
    await until(rules, kept)
    await history.getByRole('button', { name: /^Undo/ }).click()
    await until(async () => (await rules()).startOnNewPage ?? false, false)
    await history.getByRole('button', { name: /^Redo/ }).click()
    await until(rules, kept)
    expect(await Promise.all(beside.map(async (at) => (await read(at)).documentParagraph))).toEqual(untouched)

    await show('Page and sections')
    await page.getByRole('checkbox', { name: 'Show line numbers' }).click()
    const start = page.getByRole('textbox', { name: 'First line number' })
    await start.fill('5')
    await start.press('Enter')
    await page.getByRole('combobox', { name: 'Restart line numbers' }).selectOption('section')
    await page.getByRole('checkbox', { name: 'Exclude selected paragraphs' }).click()
    const counted = { step: 1, start: 5, restart: 'section' }
    await until(async () => (await read(target)).lineNumbers, { ...counted, suppressed: true })
    expect((await read('paragraph 1')).lineNumbers).toEqual({ ...counted, suppressed: false })

    await page.reload()
    await page.locator('textarea:focus').waitFor()
    await show('Page and sections')
    expect(await page.getByRole('textbox', { name: 'First line number' }).inputValue()).toBe('5')
    await show('Paragraph')
    expect(await page.getByRole('checkbox', { name: 'Keep with the next paragraph' }).isChecked()).toBe(true)
    expect(await frame()).toEqual(['#FDF7D9', ['above', 'below']])
    expect(await textsOf(boss, id)).toEqual(words)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
