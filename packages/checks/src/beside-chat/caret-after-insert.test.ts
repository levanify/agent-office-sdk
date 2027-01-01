import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { sheetWith } from '../server/changed-in-office.ts'
import { agentOf, idIn } from '../server/test-office.ts'
import { announcedExcept } from './announced-except.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const Paragraph = Schema.Struct({
  objects: Schema.TupleWithRest(Schema.Tuple([Schema.Struct({ id: Schema.String, text: Schema.String })]), [
    Schema.Unknown,
  ]),
})
const picture = {
  name: 'Panel.png',
  mimeType: 'image/png',
  buffer: Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR4nGNQ8I/HihgGu4RC/H9sCAD6W0HxCqz0nwAAAABJRU5ErkJggg==',
    'base64',
  ),
}
const chosen = async (page: Page, item: RegExp) => {
  await page.getByRole('button', { name: 'Insert', exact: true }).click()
  await page.getByRole('menuitem', { name: item }).click()
  return page.getByRole('dialog')
}
const linkNumber = async (page: Page) => {
  const dialog = await chosen(page, /^Number from a spreadsheet/)
  await dialog.getByLabel('Find a spreadsheet').fill('Sales model')
  await dialog.getByRole('button', { name: 'Find', exact: true }).click()
  await dialog.getByRole('combobox', { name: 'Spreadsheet', exact: true }).selectOption({ label: 'Sales model' })
  await dialog.getByLabel('Cell', { exact: true }).fill('Sheet1!A1')
  await dialog.getByRole('button', { name: 'Link', exact: true }).click()
}

interface Insert {
  readonly text?: string
  readonly caret?: number
  readonly word?: string
  readonly puts: (page: Page) => Promise<void>
  readonly reads: RegExp
}
const middle = /^one (?!word).+wordtwo$/su,
  end = /^one two(?!word).+word$/su
const inserts: Readonly<Record<string, Insert>> = {
  'linked number at the end': {
    text: 'Revenue in 2026 is ',
    caret: 19,
    word: ' million.',
    puts: linkNumber,
    reads: /^Revenue in 2026 is 1500 million\.$/u,
  },
  'linked number': { puts: linkNumber, reads: /^one 1500wordtwo$/u },
  reference: {
    puts: async (page) => {
      const dialog = await chosen(page, /^Reference/)
      await dialog.getByRole('combobox', { name: 'To', exact: true }).selectOption({ label: 'Bookmark Goal' })
      await dialog.getByRole('combobox', { name: 'Show', exact: true }).selectOption('text')
      await dialog.getByRole('button', { name: 'Add', exact: true }).click()
    },
    reads: /^one Targetwordtwo$/u,
  },
  citation: {
    puts: async (page) => {
      const dialog = await chosen(page, /^Publication citation/)
      await dialog.getByRole('textbox', { name: 'Source key', exact: true }).fill('report-2026')
      await dialog.getByRole('textbox', { name: 'Publication title', exact: true }).fill('Growth')
      await dialog.getByRole('textbox', { name: 'Author', exact: true }).fill('Lee')
      await dialog.getByRole('textbox', { name: 'Year', exact: true }).fill('2026')
      await dialog.getByRole('button', { name: 'Save citation' }).click()
    },
    reads: end,
  },
  'special sign': {
    puts: async (page) => {
      const dialog = await chosen(page, /^Special sign/)
      await dialog.getByRole('button', { name: 'Put in \u20AC' }).click()
    },
    reads: /^one \u20ACwordtwo$/u,
  },
  date: {
    puts: async (page) => {
      const dialog = await chosen(page, /^Word fields/)
      await dialog.getByRole('button', { name: 'Add date' }).click()
    },
    reads: /^one two\d{4}-\d{2}-\d{2}word$/u,
  },
  footnote: {
    puts: async (page) => {
      const dialog = await chosen(page, /^Footnote/)
      await dialog.getByRole('textbox').fill('Audited')
      await dialog.getByRole('button', { name: 'Add', exact: true }).click()
    },
    reads: middle,
  },
  endnote: {
    puts: async (page) => {
      await chosen(page, /^Endnote/)
      await page.getByRole('textbox', { name: 'New endnote' }).fill('Preliminary')
      await page.getByRole('button', { name: 'Add endnote' }).click()
    },
    reads: middle,
  },
  equation: {
    puts: async (page) => {
      const dialog = await chosen(page, /^Equation/)
      await dialog.getByRole('button', { name: 'Insert equation' }).click()
    },
    reads: middle,
  },
  'template slot': {
    text: 'one {{client}}two',
    caret: 14,
    puts: async (page) => {
      const dialog = await chosen(page, /^Template data/)
      await dialog.getByLabel('client', { exact: true }).fill('Acme')
      await dialog.getByRole('button', { name: 'Fill', exact: true }).click()
    },
    reads: /^one Acmewordtwo$/u,
  },
  picture: {
    text: '',
    caret: 0,
    puts: async (page) => {
      const dialog = await chosen(page, /^Picture/)
      await dialog.locator('input[type=file]').setInputFiles(picture)
      await page.getByRole('region', { name: 'Size', exact: true }).waitFor()
    },
    reads: /^(?!word).+word$/su,
  },
}

it('W04 L01 leaves the caret behind everything that is put in at the caret, so that the next word follows it [cap:DO-01] [cap:DO-44]', async () => {
  const site = await Site.open({ announced: await announcedExcept() })
  try {
    const { boss, shared } = await site.found()
    await sheetWith(boss, 'Sales model', [[1500]], shared)
    const id = idIn(await boss.do('create', { type: 'document', title: 'Carets', in: shared })),
      rows = Object.entries(inserts),
      texts = [...rows.map(([, { text = 'one two' }]) => text), 'one two', 'Target']
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: texts.map((paragraph) => ({ paragraph })) },
      { edit: 'bookmark', at: `paragraph ${texts.length}`, name: 'Goal', part: { find: 'Target' } },
    ])
    const agent = await agentOf(boss),
      read = async (place: string) =>
        Schema.decodeUnknownSync(Paragraph)(await agent.read(id, { what: 'object', place })).objects[0],
      blocks = await Promise.all(texts.map(async (_, i) => (await read(`paragraph ${i + 1}`)).id)),
      { page, problems } = await site.as(boss, `/files/${id}`, { width: 1600, height: 980 }),
      stand = async (place: string, caret: number) => {
        await page.goto(new URL(`/files/${id}?place=${place}`, page.url()).href)
        await page.locator('textarea:focus').waitFor()
        await page.keyboard.press('Home')
        for (let i = 0; i < caret; i++) await page.keyboard.press('ArrowRight')
      }
    page.setDefaultTimeout(15_000)
    for (const [i, [name, { caret = 4, word = 'word', puts, reads }]] of rows.entries()) {
      const block = blocks[i] ?? ''
      try {
        await stand(block, caret)
        await puts(page)
        await page.getByRole('dialog').waitFor({ state: 'hidden' })
        await page.locator('textarea:focus').waitFor()
        await page.keyboard.type(`${word}s`)
        await page.keyboard.press('Backspace')
        await until(async () => (await read(block)).text.includes(word), true, 20)
        await until(async () => reads.test((await read(block)).text), true, 4)
      } catch (error) {
        throw new Error(`${name}: ${(await read(block)).text}`, { cause: error })
      }
    }

    const other = blocks[rows.length] ?? ''
    await stand(other, 4)
    await agent.edit(id, [{ edit: 'setText', at: other, text: 'NEW ', part: { from: 4, to: 4 } }])
    await until(() => page.getByRole('textbox', { name: 'Document', exact: true }).inputValue(), 'one NEW two', 20)
    await page.keyboard.type('my ')
    await until(async () => (await read(other)).text, 'one my NEW two', 20)
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 420_000)
