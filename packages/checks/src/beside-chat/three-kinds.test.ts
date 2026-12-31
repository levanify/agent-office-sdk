import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Page } from 'playwright-core'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { holderOf, idIn, listIn, type Caller } from '../server/test-office.ts'
import { builtPage } from './built-pages.ts'
import { saved, tabs, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const chatPage = await builtPage('chat')
const Words = giving({ place: Schema.String, text: Schema.optional(Schema.String) }),
  Posted = Schema.Struct({ text: Schema.String, selection: Schema.optional(giving({ place: Schema.String })) })
describe('a spreadsheet, a deck and a document in one workspace', () => {
  let site: Site, boss: Caller, sheet: string, deck: string, letter: string
  const wordsOf = async (id: string): Promise<readonly string[]> =>
    listIn(await boss.read(id), 'text', Words).map(({ text }) => text ?? '')
  const tab = (page: Page, title: string) =>
    page.getByRole('navigation', { name: 'Open files' }).getByRole('button', { name: title, exact: true })
  const allOpen = async () => {
    const made = await site.as(boss)
    for (const title of ['Slides', 'Letter', 'Numbers']) {
      await made.page.getByRole('button', { name: 'My files', exact: true }).click()
      await made.page.getByRole('main').getByRole('button', { name: title, exact: true }).click()
      await made.page
        .getByRole('navigation', { name: 'Open files' })
        .getByRole('button', { name: title, exact: true })
        .waitFor()
    }
    await made.page.getByRole('grid').waitFor()
    return made
  }
  beforeAll(async () => {
    site = await Site.open()
    boss = (await site.found()).boss
    sheet = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Numbers' }))
    deck = idIn(await boss.do('create', { type: 'deck', title: 'Slides' }))
    letter = idIn(await boss.do('create', { type: 'document', title: 'Letter' }))
    await boss.edit(sheet, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Region', 'Sales'],
          ['North', 120],
          ['South', 80],
        ],
      },
    ])
    await boss.edit(deck, [
      { edit: 'addSlide', layout: 'Title and Content', where: 'end', title: 'Sales', texts: ['North leads'] },
    ])
    await boss.edit(letter, [
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [{ paragraph: 'North sold the most.' }, { paragraph: 'South sold less.' }],
      },
    ])
  }, 240_000)
  afterAll(async () => {
    await site.close()
  })

  it('U10 copies cells from the spreadsheet to a slide and to the document', async () => {
    const { page, context } = await allOpen()
    await toCell(page, 'A1:B3')
    await page.keyboard.press('ControlOrMeta+c')
    await tab(page, 'Slides').click()
    await page.getByRole('textbox', { name: 'Slide 1' }).focus()
    await page.keyboard.press('ControlOrMeta+v')
    await until(
      async () => JSON.stringify(await boss.read(deck)),
      expect.stringMatching(/Region.*Sales.*North.*120.*South.*80/),
    )
    await tab(page, 'Letter').click()
    await page.getByRole('textbox', { name: 'Document' }).focus()
    await page.keyboard.press('ControlOrMeta+v')
    await until(
      async () => JSON.stringify(await boss.read(letter)),
      expect.stringMatching(/Region.*Sales.*North.*120.*South.*80/),
    )
    expect((await tabs(page)).length).toBe(3)
    await context.close()
  })
  it('U10 keeps what was typed in each file when the person goes from tab to tab without pressing Enter', async () => {
    const { page, context } = await allOpen()
    await toCell(page, 'D1')
    await page.keyboard.type('half a thought')
    await tab(page, 'Letter').click()
    const text = page.getByRole('textbox', { name: 'Document' })
    await text.focus()
    await page.keyboard.press('ControlOrMeta+Home')
    await page.keyboard.type('Dear Nia, ')
    await tab(page, 'Slides').click()
    await page.getByRole('textbox', { name: 'Slide 1' }).waitFor()
    await tab(page, 'Letter').click()
    await text.waitFor()
    await saved(page)
    expect((await wordsOf(letter)).join(' ')).toContain('Dear Nia, ')
    await tab(page, 'Numbers').click()
    await page.getByRole('grid').waitFor()
    await page.keyboard.press('Enter')
    await saved(page)
    await until(
      async () => JSON.stringify(await boss.read(sheet, { place: 'Sheet1!D1' })),
      expect.stringContaining('half a thought'),
    )
    expect(await tabs(page)).toEqual(['Slides', 'Letter', 'Numbers'])
    await context.close()
  })
  it('U10 has comments and a history on each of the three', async () => {
    const { page, context } = await allOpen()
    for (const title of ['Numbers', 'Slides', 'Letter']) {
      await tab(page, title).click()
      await page.getByRole('button', { name: /^Comments/ }).click()
      const comments = page.getByRole('complementary', { name: 'Comments' })
      await comments.getByRole('textbox').fill(`A remark about ${title}`)
      await comments.getByRole('button', { name: 'Comment', exact: true }).click()
      await comments.getByRole('listitem').getByText(`A remark about ${title}`).waitFor()
      await saved(page)
      await page.getByRole('button', { name: 'History' }).click()
      await page
        .getByRole('complementary', { name: 'History' })
        .getByText(/Commented on/)
        .first()
        .waitFor()
    }
    for (const id of [sheet, deck, letter])
      expect(JSON.stringify(await boss.do('fetch', { id, what: 'comments' }))).toContain('A remark about')
    await context.close()
  })
  it('U05 U10 opens a shape, a sentence and a chart from the chat, and sends each with a message', async () => {
    const address = await site.chat(chatPage),
      { page, context } = await site.window(),
      posted: (typeof Posted.Type)[] = [],
      about = page.locator('.about')
    page.on('request', (request) => {
      if (request.method() === 'POST' && request.url().endsWith('/chat'))
        posted.push(Schema.decodeUnknownSync(Posted)(request.postDataJSON()))
    })
    const ask = async (text: string): Promise<void> => {
      await page.getByLabel('Message').fill(text)
      await page.getByRole('button', { name: 'Send', exact: true }).click()
      await until(() => page.getByText('Working').count(), 0)
    }
    await page.goto(address)
    await page.getByRole('button', { name: 'Build the budget' }).click()
    await page.getByText('are ready').waitFor({ timeout: 60_000 })
    await page.getByLabel('Chat').locator('.ao-card', { hasText: 'Budget slides' }).click()
    await until(() => about.innerText(), expect.stringContaining('Slide 1/Title 1'))
    await ask('What does this say?')
    await page.getByLabel('Chat').locator('.ao-card', { hasText: 'Budget note' }).click()
    await until(() => about.innerText(), expect.stringContaining('paragraph 2'))
    await ask('And this?')
    const nia = holderOf(site.office, await (await fetch(`${address}/office-token`, { method: 'POST' })).text()),
      budget =
        listIn(await nia.do('search', {}), 'results', Schema.Struct({ id: Schema.String, type: Schema.String })).find(
          (item) => item.type === 'spreadsheet',
        )?.id ?? ''
    await nia.edit(budget, [
      { edit: 'addChart', on: 'Sheet1!E2', kind: 'column', title: 'Profit', data: { range: 'Sheet1!A1:C4' } },
    ])
    await until(() => tabs(page), expect.arrayContaining(['Budget (changed)']))
    await page.getByLabel('Chat').locator('.ao-card', { hasText: 'Made the budget' }).click()
    await until(() => about.innerText(), expect.stringContaining('Sheet1!A1:C4'))
    const grid = await page.getByRole('grid').boundingBox()
    await page.mouse.click((grid?.x ?? 0) + 34 + 4 * 64 + 40, (grid?.y ?? 0) + 120)
    await until(() => about.innerText(), expect.stringMatching(/Chart/))
    await ask('And this chart?')
    expect(posted.map(({ selection }) => selection?.place)).toEqual([
      undefined,
      'Slide 1/Title 1',
      'paragraph 2',
      expect.stringMatching(/Chart/),
    ])
    await context.close()
  }, 60_000)
})
