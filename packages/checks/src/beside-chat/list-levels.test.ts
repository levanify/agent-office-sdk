import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn, numberIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

async function show(page: Page) {
  await page.getByRole('button', { name: 'Layout', exact: true }).click()
  await page.getByRole('menuitem', { name: 'Paragraph', exact: true }).click()
  await page.getByRole('region', { name: 'Where the text stands' }).waitFor()
}
const item = Schema.Struct({
  objects: Schema.Tuple([Schema.Struct({ id: Schema.String, text: Schema.String, kind: Schema.String })]),
})
it('W02 indents a numbered item, resumes from its parent across a break and undoes a custom restart [cap:DO-12]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Series' }))
    await boss.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: ['Start', 'Nested', 'Aside', 'Return'].map((paragraph) => ({ paragraph })),
      },
      { edit: 'setList', paragraphs: ['paragraph 1', 'paragraph 2'], list: { numbers: '1.1.1' } },
      { edit: 'setParagraphStyle', at: 'paragraph 4', style: { startOnNewPage: true } },
    ])
    const agent = await agentOf(boss)
    const read = async (place: string) =>
      Schema.decodeUnknownSync(item)(await agent.read(id, { what: 'object', place })).objects[0]
    const start = await read('paragraph 1'),
      nested = await read('paragraph 2'),
      aside = await read('paragraph 3'),
      back = await read('paragraph 4')
    const open = async (at: string) => {
      const { page } = await site.as(boss, '/files/' + id + '?place=' + at, { width: 1600, height: 900 })
      await show(page)
      return page
    }
    const first = await open(nested.id)
    const level = first.getByRole('combobox', { name: 'List level', exact: true })
    expect(await level.count()).toBe(1)
    expect(await level.inputValue()).toBe('1')
    await level.selectOption('2')
    await until(() => read(nested.id), { ...nested, kind: 'list item 1.1' })
    const next = await open(back.id)
    const resume = next.getByRole('combobox', { name: 'Continue from', exact: true })
    await resume.selectOption({ label: '1. Start' })
    await until(() => read(back.id), { ...back, kind: 'list item 2.' })
    const box = next.getByRole('textbox', { name: 'Restart at', exact: true })
    const apply = next.getByRole('button', { name: 'Restart numbering', exact: true })
    for (const invalid of ['', '-1', '3.5', '32768']) {
      await box.fill(invalid)
      expect(await apply.isDisabled()).toBe(true)
    }
    await box.fill('7')
    await apply.click()
    await until(() => read(back.id), { ...back, kind: 'list item 7.' })
    await next.getByRole('toolbar', { name: 'Editing' }).getByRole('button', { name: /^Undo/ }).click()
    await until(() => read(back.id), { ...back, kind: 'list item 2.' })
    expect(await read(start.id)).toEqual(start)
    expect(await read(aside.id)).toEqual(aside)
    await next.reload()
    await show(next)
    expect(await next.getByRole('combobox', { name: 'List level', exact: true }).inputValue()).toBe('1')
    expect(await next.getByRole('checkbox', { name: 'Begin on a new page' }).isChecked()).toBe(true)
  } finally {
    await site.close()
  }
}, 180_000)

it('W04 preserves paragraph border and page controls beside the list settings [cap:DO-05] [cap:DO-22]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Paragraph' }))
    const base = numberIn(
      await boss.edit(id, [
        { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Paragraph' }, { paragraph: 'Following' }] },
      ]),
    )
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    await show(page)
    const revision = async () => numberIn(await boss.read(id))
    await page.getByRole('button', { name: 'Left border', exact: true }).click()
    await until(revision, base + 1)
    await page.getByRole('button', { name: 'Right border', exact: true }).click()
    await until(revision, base + 2)
    const widows = page.getByRole('checkbox', { name: 'Prevent single lines at page breaks' })
    const before = await widows.isChecked()
    await widows.click()
    await until(revision, base + 3)
    const keep = page.getByRole('checkbox', { name: 'Keep with the next paragraph' })
    const pair = await keep.isChecked()
    await keep.click()
    await until(revision, base + 4)
    await page.reload()
    await show(page)
    expect(await widows.isChecked()).toBe(!before)
    expect(await keep.isChecked()).toBe(!pair)
  } finally {
    await site.close()
  }
}, 180_000)
