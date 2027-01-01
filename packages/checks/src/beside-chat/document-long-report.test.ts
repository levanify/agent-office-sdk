import { readFile } from 'node:fs/promises'
import { isRefusal } from '@office/core'
import { documents, openSnapshot } from '@office/doc'
import { shelfContext } from '@office/draw'
import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { picture } from '../decks/try-deck.ts'
import { partOf } from '../engines/changed-package.ts'
import { given, sent, textsOf } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { saved as everythingSaved, until } from './hands.ts'
import { Site } from './site.ts'

const sentence =
  'Revenue in the northern region rose again this quarter, while the cost of transport stayed level and stock fell. '
const chapters = Array.from({ length: 12 }, (_, i) => i + 1)
const rowsOf = (chapter: number) => [
  ['Region', 'Plan', 'Actual'],
  ...['North', 'East', 'South', 'West'].map((region, i) => [
    `${region} ${chapter}`,
    `${chapter}00${i}`,
    `${chapter}50${i}`,
  ]),
]
const reportWith = (upload: string) =>
  chapters.flatMap((chapter) => [
    { paragraph: `Chapter ${chapter}`, named: 'Heading 1' },
    ...Array.from({ length: 6 }, (_, i) => ({ paragraph: `${chapter}.${i + 1} ${sentence.repeat(3).trim()}` })),
    { table: { content: rowsOf(chapter) } },
    { paragraph: `Table ${chapter} closes the chapter` },
    ...(chapter % 3 === 0 ? [{ picture: { upload, description: `Chart of chapter ${chapter}` } }] : []),
  ])
const Places = Schema.Struct({ text: Schema.Array(Schema.Struct({ place: Schema.String, text: Schema.String })) })
const Found = Schema.Struct({ objects: Schema.Tuple([Schema.Struct({ id: Schema.String })]) })
function wordsInside(bytes: Uint8Array): readonly string[] {
  const host = { context: shelfContext },
    opened = documents.importOffice(bytes, 'Report.docx', host)
  if (isRefusal(opened)) throw new Error(opened.message)
  const saved = opened.save()
  if (isRefusal(saved)) throw new Error(saved.message)
  const reader = openSnapshot(saved)
  return reader.paragraphs.map((p) => reader.inline(p).text)
}
const notesAndPictures = (bytes: Uint8Array) => ({
  notes: partOf(bytes, 'word/footnotes.xml').match(/Unaudited figures \d+/g),
  pictures: partOf(bytes, 'word/document.xml').match(/<pic:pic\b/g)?.length,
})
const withoutPages = (lines: readonly string[]) => lines.map((line) => line.split('\t')[0]?.trim() ?? '')
async function pick(page: Page, menu: string, item: string) {
  await page.getByRole('button', { name: menu, exact: true }).click()
  await page
    .getByRole('menuitem', { name: item, exact: true })
    .or(page.getByRole('menuitemcheckbox', { name: item, exact: true }))
    .click()
}
async function fill(page: Page, part: string, name: string, value: string) {
  const field = page
    .getByRole('region', { name: part, exact: true })
    .getByRole('textbox', { name: new RegExp(`^${name}`) })
  await field.fill(value)
  await field.press('Enter')
}

it('W01 W04 W05 W06 lays out a long report by hand, takes every step back, repeats it, and keeps every word in the Word file [cap:DO-01] [cap:DO-03] [cap:DO-06] [cap:DO-15] [cap:DO-17] [cap:DO-20] [cap:DO-21] [cap:DO-24] [cap:DO-25]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Annual report' }))
    const upload = await sent(boss, 'Chart.png', picture)
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: reportWith(upload) }])
    const texts = () => textsOf(boss, id, { limit: 500 })
    const at = async (words: string) => {
      const line = Schema.decodeUnknownSync(Places)(await boss.read(id, { limit: 500 })).text.find((one) =>
        one.text.startsWith(words),
      )
      return Schema.decodeUnknownSync(Found)(await boss.read(id, { what: 'object', place: line?.place ?? words }))
        .objects[0].id
    }
    for (const chapter of chapters)
      await boss.edit(id, [
        { edit: 'addFootnote', at: await at(`${chapter}.3 `), text: `Unaudited figures ${chapter}` },
      ])
    const original = await texts(),
      file = await given(boss, id),
      filed = wordsInside(file),
      kept = notesAndPictures(file)
    for (const chapter of chapters) expect(filed).toEqual(expect.arrayContaining(rowsOf(chapter).flat()))
    expect(kept).toEqual({ notes: chapters.map((chapter) => `Unaudited figures ${chapter}`), pictures: 4 })
    const { page, problems } = await site.as(boss, `/files/${id}?place=${await at('6.2 ')}`, {
      width: 1600,
      height: 900,
    })
    const caretReady = () => page.locator('textarea:focus').waitFor()
    const go = async (words: string) => {
      await everythingSaved(page)
      await page.goto(new URL(`/files/${id}?place=${await at(words)}`, page.url()).href)
      await caretReady()
      await page.keyboard.press('Home')
    }
    await caretReady()
    await page.keyboard.press('Home')
    await page.keyboard.type('Checked: ')
    for (let i = 0; i < 9; i++) await page.keyboard.press('Shift+ArrowLeft')
    await page.getByRole('button', { name: /^Bold/ }).click()
    await pick(page, 'Highlight', 'Yellow')
    await pick(page, 'Layout', 'Paragraph')
    await page.getByRole('combobox', { name: 'Alignment' }).selectOption('justified')
    await fill(page, 'Where the text stands', 'Indent', '36')
    await page.getByRole('combobox', { name: 'First line' }).selectOption('out')
    await page.getByRole('button', { name: 'Line above' }).click()
    await page.keyboard.press('ControlOrMeta+f')
    await page.getByRole('textbox', { name: 'Find', exact: true }).fill('Revenue')
    await page.getByRole('textbox', { name: 'Replace with' }).fill('Turnover')
    await page.getByRole('button', { name: 'Replace all' }).click()
    await page.getByText('216 places replaced').waitFor()
    const revised = (line: string) =>
      (line.startsWith('6.2 ') ? 'Checked: ' + line : line).replaceAll('Revenue', 'Turnover')
    const written = original.map(revised)
    await until(texts, written)

    const history = page.getByRole('toolbar', { name: 'Editing' })
    const undo = history.getByRole('button', { name: /^Undo/ }),
      redo = history.getByRole('button', { name: /^Redo/ })
    const everything = async (button: typeof undo) => {
      for (let i = 0; i < 60 && (await button.isEnabled()); i++) await button.click()
      expect(await button.isEnabled()).toBe(false)
    }
    await everything(undo)
    await until(texts, original)
    await everything(redo)
    await until(texts, written)

    await go('Chapter 9')
    await pick(page, 'Insert', 'Section break')
    await page.getByRole('button', { name: 'Begin', exact: true }).click()
    await pick(page, 'Layout', 'Page and sections')
    await page.getByRole('combobox', { name: 'Direction' }).selectOption('landscape')
    await fill(page, 'Columns', 'How many', '2')
    await page.getByRole('checkbox', { name: 'Show line numbers' }).click()
    await pick(page, 'Layout', 'Header, footer and page numbers')
    await page.getByRole('checkbox', { name: 'In all sections' }).click()
    await page
      .getByRole('region', { name: 'Footer', exact: true })
      .getByRole('button', { name: 'Page number', exact: true })
      .click()
    await page.getByRole('combobox', { name: 'Numbers look like' }).selectOption('i')
    await go('Chapter 1')
    await pick(page, 'Insert', 'Table of contents')
    const dialog = page.getByRole('dialog', { name: 'Add a table of contents' })
    await dialog.getByRole('textbox', { name: 'Title' }).fill('')
    await dialog.getByRole('button', { name: 'Add', exact: true }).click()
    const entries = async () => (await texts()).filter((line) => /^Chapter \d+\t/.test(line))
    await until(
      async () => withoutPages(await entries()),
      chapters.map((chapter) => `Chapter ${chapter}`),
    )
    const pages = (await entries()).map((line) => line.split('\t')[1])
    expect(pages.slice(8).every((shown) => /^[ivxl]+$/.test(shown ?? ''))).toBe(true)
    const footer = '1'
    await until(async () => (await texts()).filter((line) => !/^Chapter \d+\t/.test(line)), [...written, footer])

    const finished = await texts()
    await page.reload()
    await caretReady()
    expect(await texts()).toEqual(finished)
    await page.getByRole('button', { name: 'Download', exact: true }).click()
    const [download] = await Promise.all([
      page.waitForEvent('download'),
      page.getByRole('menuitem', { name: 'Word file', exact: true }).click(),
    ])
    const saved = new Uint8Array(await readFile(await download.path())),
      lines = wordsInside(saved),
      inFile = withoutPages(lines),
      isEntry = (line: string) => /^Chapter \d+\t/.test(line)
    expect(lines.filter(isEntry)).toEqual(finished.filter(isEntry))
    expect(notesAndPictures(saved)).toEqual(kept)
    const [heading, ...rest] = withoutPages(filed).map(revised),
      contents = chapters.map((chapter) => `Chapter ${chapter}`)
    expect(inFile.filter((line) => line !== '')).toEqual([heading, ...contents, ...rest].filter((line) => line !== ''))
    await page.getByRole('button', { name: 'Continuous layout' }).click()
    await page.getByText('Continuous layout ✓').waitFor()
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 300_000)
