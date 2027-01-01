import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { textsOf } from '../server/changed-in-office.ts'
import { agentOf, idIn, type Caller } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const Head = Schema.Struct({ kind: Schema.String, pages: Schema.String, text: Schema.String })
const Setup = Schema.Struct({
  objects: Schema.Tuple([
    Schema.Struct({
      documentSection: Schema.Struct({
        direction: Schema.String,
        starts: Schema.String,
        margins: giving({ left: Schema.Finite }),
        pageNumbers: Schema.Struct({ look: Schema.String, start: Schema.optional(Schema.Finite) }),
        runningHeads: Schema.Array(Head),
      }),
    }),
  ]),
})
const setupOf = (agent: Caller, id: string) => async (section: number) =>
  Schema.decodeUnknownSync(Setup)(await agent.read(id, { what: 'object', place: `Page setup of section ${section}` }))
    .objects[0].documentSection
const menu = async (page: Page, name: string, item: string) => {
  await page.getByRole('button', { name, exact: true }).click()
  await page.getByRole('menuitem', { name: item }).click()
}
const placeOf = async (who: Caller, id: string, place: string) =>
  Schema.decodeUnknownSync(Schema.Struct({ objects: Schema.Tuple([Schema.Struct({ id: Schema.String })]) }))(
    await who.read(id, { what: 'object', place }),
  ).objects[0].id

it('W04 W05 starts an annex section, turns it, sets its margin, opening header and page numbers in the editor [cap:DO-17] [cap:DO-18] [cap:DO-19] [cap:DO-21] [cap:DO-24]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Report' }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: ['Cover', 'Annex'].map((paragraph) => ({ paragraph })) },
      { edit: 'setSection', section: 'all', margins: { left: 72 } },
    ])
    const setup = setupOf(await agentOf(boss), id)
    const annex = await placeOf(boss, id, 'paragraph 2')
    const { page } = await site.as(boss, `/files/${id}?place=${annex}`, { width: 1600, height: 900 })
    await page.locator('textarea:focus').waitFor()
    await page.keyboard.press('Home')
    await menu(page, 'Insert', 'Section break')
    await page.getByRole('button', { name: 'Begin', exact: true }).click()
    await until(async () => (await setup(2)).starts, 'next page')
    await menu(page, 'Layout', 'Page and sections')
    await page.getByRole('combobox', { name: 'This section begins' }).selectOption('odd page')
    await page.getByRole('combobox', { name: 'Direction' }).selectOption('landscape')
    const left = page.getByRole('region', { name: 'Margins' }).getByRole('textbox', { name: /^Left/ })
    await left.fill('100')
    await left.press('Enter')
    const shown = async (section: number) => {
      const { starts, direction, margins } = await setup(section)
      return { starts, direction, left: margins.left }
    }
    const turned = { starts: 'odd page', direction: 'landscape', left: 100 }
    await until(() => shown(2), turned)
    expect(await shown(1)).toEqual({ starts: 'next page', direction: 'portrait', left: 72 })

    await menu(page, 'Layout', 'Header, footer and page numbers')
    await page.getByRole('checkbox', { name: 'In all sections' }).uncheck()
    await page.getByRole('combobox', { name: 'Pages', exact: true }).selectOption('first')
    await page.getByRole('region', { name: 'Header', exact: true }).getByRole('button', { name: 'Page 1 of 9' }).click()
    const opening = { kind: 'header', pages: 'first', text: 'Page 1 of 1' }
    await until(async () => (await setup(2)).runningHeads.filter((h) => h.pages === 'first'), [opening])
    expect((await setup(1)).runningHeads).toEqual([])
    const header = page.getByRole('region', { name: 'Header', exact: true })
    await header.getByRole('button', { name: 'Same as the section before' }).click()
    await until(async () => (await setup(2)).runningHeads, [])
    expect(await header.getByRole('button', { name: 'Same as the section before' }).count()).toBe(0)
    await page.getByRole('combobox', { name: 'Numbers look like' }).selectOption('A')
    await until(async () => (await setup(2)).pageNumbers, { look: 'A' }, 10)
    expect((await setup(1)).pageNumbers).toEqual({ look: '1' })
    await page.getByRole('toolbar', { name: 'Editing' }).getByRole('button', { name: /^Undo/ }).click()
    await until(async () => (await setup(2)).pageNumbers, { look: '1' })
    await until(() => page.getByRole('combobox', { name: 'Numbers look like' }).inputValue(), '1')
    await page.getByRole('toolbar', { name: 'Editing' }).getByRole('button', { name: /^Undo/ }).click()
    await until(async () => (await setup(2)).runningHeads.filter((h) => h.pages === 'first'), [opening])
    await header.getByRole('button', { name: 'Same as the section before' }).waitFor()
    await page.getByRole('combobox', { name: 'Numbers look like' }).selectOption('i')
    await page.getByRole('checkbox', { name: 'Begin again in this section' }).check()
    const first = page.getByRole('textbox', { name: 'First number' })
    await first.fill('4')
    await first.press('Enter')
    await until(async () => (await setup(2)).pageNumbers, { look: 'i', start: 4 })
    const history = page.getByRole('toolbar', { name: 'Editing' })
    await history.getByRole('button', { name: /^Undo/ }).click()
    await until(async () => (await setup(2)).pageNumbers, { look: 'i', start: 1 })
    await history.getByRole('button', { name: /^Redo/ }).click()
    await until(async () => (await setup(2)).pageNumbers, { look: 'i', start: 4 })
    await page.reload()
    await page.locator('textarea:focus').waitFor()
    await menu(page, 'Layout', 'Header, footer and page numbers')
    expect(await first.inputValue()).toBe('4')
    expect(await shown(2)).toEqual(turned)
  } finally {
    await site.close()
  }
}, 180_000)
it('W06 adds a table of contents, follows an entry to its heading and keeps the entries right after a section moves [cap:DO-15]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Contents' }))
    await boss.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [
          { paragraph: 'Front' },
          { paragraph: 'Scope', named: 'Heading 1' },
          { paragraph: 'Method', named: 'Heading 1', style: { startOnNewPage: true } },
        ],
      },
    ])
    const front = await placeOf(boss, id, 'paragraph 1')
    const { page } = await site.as(boss, `/files/${id}?place=${front}`, { width: 1600, height: 900 })
    await page.locator('textarea:focus').waitFor()
    await menu(page, 'Insert', 'Table of contents')
    const dialog = page.getByRole('dialog', { name: 'Add a table of contents' })
    await dialog.getByRole('textbox', { name: 'Title' }).fill('')
    await dialog.getByRole('button', { name: 'Add', exact: true }).click()
    const entries = async () => (await textsOf(boss, id)).filter((line) => line.includes('\t'))
    const first = ['Scope\t1', 'Method\t2']
    await until(entries, first)
    const history = page.getByRole('toolbar', { name: 'Editing' })
    await history.getByRole('button', { name: /^Undo/ }).click()
    await until(entries, [])
    await history.getByRole('button', { name: /^Redo/ }).click()
    await until(entries, first)
    const method = Schema.decodeUnknownSync(
      Schema.Struct({ text: Schema.Array(Schema.Struct({ place: Schema.String, text: Schema.String })) }),
    )(await boss.read(id, {})).text.find((line) => line.text === 'Method\t2')
    await page.goto(new URL(`/files/${id}?place=${await placeOf(boss, id, method?.place ?? '')}`, page.url()).href)
    await page.locator('textarea:focus').waitFor()
    await page.keyboard.press('Home')
    const caret = await page.getByRole('textbox', { name: 'Document', exact: true }).boundingBox()
    if (caret === null) throw new Error('No caret')
    await page.keyboard.down('ControlOrMeta')
    await page.mouse.click(caret.x + 6, caret.y + caret.height / 2)
    await page.keyboard.up('ControlOrMeta')
    await page.keyboard.type('New ')
    await until(entries, ['Scope\t1', 'New Method\t2'])
    await boss.edit(id, [{ edit: 'moveBlocks', blocks: ['New Method'], where: { before: 'Scope' } }])
    await until(entries, ['New Method\t2', 'Scope\t2'])
    expect(await textsOf(boss, id)).toContain('New Method')
  } finally {
    await site.close()
  }
}, 180_000)
it('W04 reads one flowing page, keeps typing after a resize and restores the authored pages for this person only [cap:DO-23]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Flow' }))
    await boss.edit(id, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: ['One', 'Two', 'Three'].map((paragraph, i) => ({ paragraph, style: { startOnNewPage: i > 0 } })),
      },
    ])
    const setup = setupOf(await agentOf(boss), id),
      authored = await setup(1)
    const first = await placeOf(boss, id, 'paragraph 1')
    const { page } = await site.as(boss, `/files/${id}?place=${first}`, { width: 1600, height: 900 })
    const toggle = page.getByRole('button', { name: 'Continuous layout' }),
      pageNumber = page.getByRole('textbox', { name: 'Go to page' })
    await page.getByText('of 3').waitFor()
    await toggle.click()
    await until(() => toggle.getAttribute('aria-pressed'), 'true')
    expect(await pageNumber.count()).toBe(0)
    await page.setViewportSize({ width: 900, height: 700 })
    await page.keyboard.press('End')
    await page.keyboard.type(' more')
    await until(() => textsOf(boss, id), ['One more', 'Two', 'Three'])
    await page.setViewportSize({ width: 1600, height: 900 })
    await toggle.click()
    await page.getByText('of 3').waitFor()
    expect(await pageNumber.count()).toBe(1)
    expect(await setup(1)).toEqual(authored)
    await toggle.click()
    await page.reload()
    await page.getByText('of 3').waitFor()
    expect(await toggle.getAttribute('aria-pressed')).toBe('false')
  } finally {
    await site.close()
  }
}, 180_000)
