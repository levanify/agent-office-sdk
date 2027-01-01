import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { textsOf } from '../server/changed-in-office.ts'
import { agentOf, idIn, type Caller } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const Look = Schema.Struct({
  objects: Schema.Tuple([
    Schema.Struct({
      id: Schema.String,
      text: Schema.String,
      runs: Schema.Array(giving({ from: Schema.Finite, to: Schema.Finite })),
      documentParagraph: giving({ align: Schema.String }),
    }),
  ]),
})
const reader = (agent: Caller, id: string) => async (place: string) =>
  Schema.decodeUnknownSync(Look)(await agent.read(id, { what: 'object', place })).objects[0]
const menu = async (page: Page, name: string, item: string | RegExp) => {
  await page.getByRole('button', { name, exact: true }).click()
  await page
    .getByRole('menuitem', { name: item })
    .or(page.getByRole('menuitemcheckbox', { name: item }))
    .click()
}
const history = (page: Page, name: 'Undo' | 'Redo') =>
  page
    .getByRole('toolbar', { name: 'Editing' })
    .getByRole('button', { name: new RegExp(`^${name}`) })
    .click()

it('W01 W02 W08 styles, counts and replaces chosen words from the toolbar and the Find panel [cap:DO-01] [cap:DO-02] [cap:DO-06] [cap:DO-07]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Words' }))
    const lines = ['Sales rose', 'Sales fell']
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: lines.map((paragraph) => ({ paragraph })) }])
    const look = reader(await agentOf(boss), id)
    const first = (await look('paragraph 1')).id
    const runs = async (...names: readonly string[]) => {
      const { text, runs } = await look(first)
      return runs.map((run) => [text.slice(run.from, run.to), ...names.map((name) => run[name] ?? false)])
    }
    const { page } = await site.as(boss, `/files/${id}?place=${first}`, { width: 1600, height: 900 })
    await page.locator('textarea:focus').waitFor()
    await page.keyboard.press('Home')
    for (let i = 0; i < 5; i++) await page.keyboard.press('Shift+ArrowRight')
    await menu(page, 'Word count', 'Selection')
    await page.getByText('1 word · 5 characters · 5 characters without spaces').waitFor()
    await page.getByRole('button', { name: /^Bold/ }).click()
    await page.getByRole('combobox', { name: 'Font size' }).selectOption('18')
    await until(
      () => runs('bold', 'size'),
      [
        ['Sales', true, 18],
        [' rose', false, 10],
      ],
    )
    await menu(page, 'More looks of text', 'Strike through')
    await menu(page, 'Highlight', /^Yellow$/)
    const styled = [
      ['Sales', true, '#FFFF00'],
      [' rose', false, false],
    ]
    await until(() => runs('strike', 'highlight'), styled)
    await history(page, 'Undo')
    await until(async () => (await runs('highlight'))[0], ['Sales', false])
    await history(page, 'Redo')
    await until(() => runs('strike', 'highlight'), styled)

    await page.keyboard.press('ControlOrMeta+f')
    await page.getByRole('textbox', { name: 'Find', exact: true }).fill('Sales')
    await page.getByRole('textbox', { name: 'Replace with' }).fill('Revenue')
    await page.getByRole('button', { name: 'Replace all' }).click()
    await page.getByText('2 places replaced').waitFor()
    await until(() => textsOf(boss, id), ['Revenue rose', 'Revenue fell'])
    expect((await runs('strike', 'highlight'))[0]).toEqual(['Revenue', true, '#FFFF00'])
    await menu(page, 'Word count', 'Document without notes')
    await page.getByText('4 words · 24 characters · 22 characters without spaces').waitFor()
    await page.reload()
    await page.locator('textarea:focus').waitFor()
    expect(await textsOf(boss, id)).toEqual(['Revenue rose', 'Revenue fell'])
  } finally {
    await site.close()
  }
}, 180_000)
it('W01 W02 aligns, indents and spaces one paragraph and restyles every heading from the panels [cap:DO-03] [cap:DO-04] [cap:DO-11]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Proposal' }))
    const headings = ['Scope', 'Method'].map((paragraph) => ({ paragraph, named: 'Heading 1' }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [...headings, { paragraph: 'Body' }] },
      { edit: 'setTextStyle', at: 'paragraph 2', style: { italic: true } },
    ])
    const look = reader(await agentOf(boss), id)
    const heading = (await look('paragraph 1')).id,
      body = (await look('paragraph 3')).id
    const facts = async () => (await look(body)).documentParagraph
    const { page } = await site.as(boss, `/files/${id}?place=${body}`, { width: 1600, height: 900 })
    const fill = async (part: string, name: string, value: string) => {
      const field = page.getByRole('region', { name: part }).getByRole('textbox', { name: new RegExp(`^${name}`) })
      await field.fill(value)
      await field.press('Enter')
    }
    await page.locator('textarea:focus').waitFor()
    await menu(page, 'Layout', 'Paragraph')
    await page.getByRole('combobox', { name: 'Alignment' }).selectOption('justified')
    const indentField = page
      .getByRole('region', { name: 'Where the text stands' })
      .getByRole('textbox', { name: /^Indent/ })
    await indentField.fill('36')
    await page.getByRole('combobox', { name: 'First line' }).evaluate((list) => {
      if (!(list instanceof HTMLSelectElement)) return
      list.focus()
      list.value = 'out'
      list.dispatchEvent(new Event('change', { bubbles: true }))
    })
    await until(async () => [(await facts())['indent'], (await facts())['firstLine']], [36, -18])
    await fill('Space', 'Before', '6')
    await page.getByRole('combobox', { name: 'Lines' }).selectOption('points')
    await fill('Space', 'Height', '20')
    const set = { align: 'justified', indent: 36, firstLine: -18, spaceBefore: 6, lineSpacing: { points: 20 } }
    await until(async () => {
      const { align, indent, firstLine, spaceBefore, lineSpacing } = await facts()
      return { align, indent, firstLine, spaceBefore, lineSpacing }
    }, set)
    await history(page, 'Undo')
    await until(async () => (await facts())['lineSpacing'], { points: 12 })
    await history(page, 'Redo')
    await until(async () => (await facts())['lineSpacing'], { points: 20 })

    await page.goto(new URL(`/files/${id}?place=${heading}`, page.url()).href)
    await page.locator('textarea:focus').waitFor()
    await menu(page, 'Layout', 'Styles')
    const everywhere = page.getByRole('region', { name: 'Change "Heading 1" everywhere' })
    const size = everywhere.getByRole('textbox', { name: 'Size' })
    await size.fill('22')
    await size.press('Enter')
    const headingLook = async (place: string) => (await look(place)).runs.map((r) => [r['size'], r['italic']])
    await until(() => headingLook('paragraph 1'), [[22, false]])
    expect(await headingLook('paragraph 2')).toEqual([[22, true]])
    expect(await headingLook('paragraph 3')).toEqual([[10, false]])
    await page.reload()
    await page.locator('textarea:focus').waitFor()
    await menu(page, 'Layout', 'Styles')
    expect(await size.inputValue()).toBe('22')
  } finally {
    await site.close()
  }
}, 180_000)
