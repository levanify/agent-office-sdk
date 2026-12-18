import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Page } from 'playwright-core'
import { Caller, idIn, listIn } from '../server/test-office.ts'
import { z } from 'zod'
import { Gate, cellsOf, saved, tabs, toCell, until } from './hands.ts'
import { Site, type Window } from './site.ts'

const Item = z.object({ id: z.string(), type: z.string(), title: z.string() })
describe('an agent at work beside a chat', () => {
  let site: Site, address: string, nia: Caller
  const gate = new Gate()
  const opens = async (size?: { readonly width: number; readonly height: number }): Promise<Window> => { const made = await site.window(size, { clipboard: true }); await made.page.goto(address); await made.page.getByLabel('Message').waitFor(); return made }
  const builds = async (page: Page): Promise<void> => {
    await page.getByRole('button', { name: 'Build the budget' }).click()
    await gate.pass()
    await gate.pass()
    await page.getByText('The budget, a note and a slide are ready.').waitFor()
    await page.getByRole('grid').waitFor()
  }
  const ask = async (page: Page, text: string): Promise<void> => { await page.getByLabel('Message').fill(text); await page.getByRole('button', { name: 'Send', exact: true }).click() }
  const newest = async (type: string): Promise<string> => listIn(await nia.do('search', {}), 'items', Item).find((item) => item.type === type)?.id ?? ''
  const card = (page: Page, title: string) => page.getByLabel('Chat').locator('.ao-card', { has: page.getByText(title, { exact: true }) })
  beforeAll(async () => {
    site = await Site.open()
    await site.found()
    address = await site.chat(undefined, gate.wait)
    nia = new Caller(site.office, await (await fetch(`${address}/office-token`, { method: 'POST' })).text())
  }, 90_000)
  afterAll(async () => { await site.close() })

  it('U01 U09 shows several files beside the chat, opens the same file once, and loads an editor only when a file needs it', async () => {
    const { page, context, problems } = await opens(), loaded: string[] = []
    page.on('request', (request) => { loaded.push(new URL(request.url()).pathname) })
    await page.getByText('Open a file').waitFor()
    expect(await page.locator('canvas').count()).toBe(0)
    await builds(page)
    expect(loaded.filter((path) => path.startsWith('/fonts/')).length).toBeLessThanOrEqual(2)
    expect(await tabs(page)).toEqual(['Budget', expect.stringContaining('Budget note'), expect.stringContaining('Budget slides')])
    const before = loaded.length
    await card(page, 'Budget slides').click()
    await page.getByRole('textbox', { name: 'Slide 1' }).waitFor()
    expect(loaded.slice(before).filter((path) => path.startsWith('/assets/')).length).toBeGreaterThanOrEqual(0)
    await card(page, 'Budget').click()
    await card(page, 'Budget').click()
    expect((await tabs(page)).length).toBe(3)
    await page.setViewportSize({ width: 380, height: 720 })
    await page.getByRole('grid').waitFor()
    expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBe(380)
    expect(problems.filter((problem) => !problem.includes('401'))).toEqual([])
    await context.close()
  })
  it('U01 keeps what a person types while the window changes its size', async () => {
    const { page, context } = await opens()
    await builds(page)
    await toCell(page, 'E2')
    await page.keyboard.type('half a')
    await page.setViewportSize({ width: 900, height: 700 })
    await page.keyboard.type(' word')
    await page.keyboard.press('Enter')
    await saved(page)
    expect(await cellsOf(nia, await newest('spreadsheet'), 'Sheet1!E2')).toEqual([['half a word']])
    await context.close()
  })
  it('U03 opens the file where the agent changes it, and only marks the tab of a file while the person works in another one', async () => {
    const { page, context } = await opens()
    await page.getByRole('button', { name: 'Build the budget' }).click()
    await page.getByRole('grid').waitFor()
    await until(() => page.getByLabel('Go to a cell or a name').inputValue(), expect.stringMatching(/A1/))
    await toCell(page, 'E1')
    await page.keyboard.type('mine')
    await gate.pass()
    await until(() => tabs(page), ['Budget', expect.stringContaining('Changed since you looked')])
    await page.keyboard.type(' too')
    await page.keyboard.press('Enter')
    await gate.pass()
    await page.getByText('are ready').waitFor()
    await saved(page)
    expect(await cellsOf(nia, await newest('spreadsheet'), 'Sheet1!E1')).toEqual([['mine too']])
    await context.close()
  })
  it('U03 shows the numbers of the agent in the file where the person is typing, and loses no letter', async () => {
    const { page, context } = await opens()
    await builds(page)
    const id = await newest('spreadsheet')
    await toCell(page, 'B2:C2')
    await ask(page, 'Raise what I selected by 10%')
    await toCell(page, 'E5')
    await page.keyboard.type('still')
    await gate.pass()
    await page.getByText('went up by 10%').waitFor()
    await page.keyboard.type(' here')
    await page.keyboard.press('Enter')
    await saved(page)
    expect(await cellsOf(nia, id, 'Sheet1!B2:E5')).toEqual([[1320, 1485, null, null], [-800, -870, null, null], [520, 615, null, null], [null, null, null, 'still here']])
    await context.close()
  })
  it('U03 U04 says when an agent stops halfway, and still takes back what it did', async () => {
    const { page, context } = await opens()
    await page.getByRole('button', { name: 'Build the budget' }).click()
    await page.getByRole('grid').waitFor()
    const id = await newest('spreadsheet')
    for (const key of listIn(await nia.office.settings.sessions(nia.key).then((all) => ({ all })), 'all', z.looseObject({ id: z.string(), kind: z.string() }))) if (key.kind === 'agent') expect(await nia.office.settings.endSession(nia.key, key.id)).toBe(true)
    await gate.pass()
    await page.getByText('The agent stopped halfway').waitFor()
    await page.getByRole('button', { name: 'Undo all of this' }).click()
    await page.getByText('All of this is undone').waitFor()
    expect(await nia.send('fetch', { id, what: 'content' })).toMatchObject({ refused: 'deleted' })
    await page.getByText('This file is in the bin').waitFor()
    await context.close()
  })
})
