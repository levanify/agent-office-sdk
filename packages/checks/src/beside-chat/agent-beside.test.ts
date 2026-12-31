import { afterAll, afterEach, beforeAll, describe, expect, it } from 'vitest'
import type { Page } from 'playwright-core'
import { holderOf, listIn, type Caller } from '../server/test-office.ts'
import { Schema } from 'effect'
import { builtPage } from './built-pages.ts'
import { Gate, cellsOf, saved, tabs, toCell, until } from './hands.ts'
import { Site, type Window } from './site.ts'

const chatPage = await builtPage('chat')
const Item = Schema.Struct({ id: Schema.String, type: Schema.String, title: Schema.String })
describe('an agent at work beside a chat', () => {
  let site: Site, address: string, nia: Caller
  const gate = new Gate(),
    open: Window[] = []
  const opens = async (size?: { readonly width: number; readonly height: number }): Promise<Window> => {
    const made = await site.window(size, { clipboard: true })
    open.push(made)
    await made.page.goto(address)
    await made.page.getByLabel('Message').waitFor()
    return made
  }
  const builds = async (page: Page): Promise<void> => {
    await page.getByRole('button', { name: 'Build the budget' }).click()
    await gate.pass()
    await gate.pass()
    await page.getByText('The budget, a note and a slide are ready.').waitFor()
    await page.getByRole('grid').waitFor()
  }
  const ask = async (page: Page, text: string): Promise<void> => {
    await page.getByLabel('Message').fill(text)
    await page.getByRole('button', { name: 'Send', exact: true }).click()
  }
  const raises = async (page: Page, place: string): Promise<void> => {
    await toCell(page, place)
    await until(() => page.locator('.about').innerText(), expect.stringContaining(`Sheet1!${place}`))
    await ask(page, 'Raise what I selected by 10%')
  }
  const newest = async (type: string): Promise<string> =>
    listIn(await nia.do('search', {}), 'results', Item).find((item) => item.type === type)?.id ?? ''
  const folders = async (): Promise<number> => {
    const space = listIn(await nia.do('search', {}), 'results', Item).find((item) => item.type === 'workspace')?.id
    return listIn(await nia.do('fetch', { id: space, what: 'items' }), 'items', Item).filter(
      (item) => item.type === 'folder',
    ).length
  }
  const card = (page: Page, title: string) =>
    page.getByLabel('Chat').locator('.ao-card', { has: page.getByText(title, { exact: true }) })
  beforeAll(async () => {
    site = await Site.open()
    await site.found()
    address = await site.chat(chatPage, gate.wait)
    nia = holderOf(site.office, await (await fetch(`${address}/office-token`, { method: 'POST' })).text())
  }, 240_000)
  afterEach(async () => {
    await Promise.all(open.splice(0).map(({ context }) => context.close()))
    gate.forget()
  })
  afterAll(async () => {
    await site.close()
  })

  it('U04 undoes one request over several files, with the folder it made, or nothing', async () => {
    const { page, context } = await opens()
    await builds(page)
    const id = await newest('spreadsheet')
    await page.getByRole('button', { name: 'Undo all of this' }).click()
    const question = page.getByRole('dialog')
    await question.getByText('Budget slides').waitFor()
    expect(await question.getByRole('listitem').allInnerTexts()).toEqual(
      expect.arrayContaining([expect.stringContaining('Budget note')]),
    )
    await page.getByRole('button', { name: 'No, leave it' }).click()
    await page.getByRole('button', { name: 'Undo all of this' }).waitFor()
    expect(await cellsOf(nia, id, 'Sheet1!B2')).toEqual([[1200]])
    expect(await folders()).toBe(1)
    await page.getByRole('button', { name: 'Undo all of this' }).click()
    await page.getByRole('button', { name: 'Yes, go ahead' }).click()
    await page.getByText('All of this is undone').waitFor()
    expect(await folders()).toBe(0)
    const left = listIn(await nia.do('search', {}), 'results', Item)
    expect(left.some((item) => item.id === id)).toBe(false)
    await context.close()
  })
  it('U01 U09 shows several files beside the chat, opens the same file once, and loads an editor only when a file needs it', async () => {
    const { page, context, problems } = await opens(),
      loaded: string[] = []
    page.on('request', (request) => {
      loaded.push(new URL(request.url()).pathname)
    })
    await page.getByText('Nothing in here yet').waitFor()
    expect(await page.locator('canvas').count()).toBe(0)
    await builds(page)
    expect(loaded.filter((path) => path.startsWith('/fonts/')).length).toBeLessThanOrEqual(2)
    await until(() => tabs(page), ['Budget', 'Budget note (changed)', 'Budget slides (changed)'])
    const before = loaded.length
    await card(page, 'Budget slides').click()
    await page.getByRole('textbox', { name: /Slide 1|Title/ }).waitFor()
    expect(loaded.slice(before).filter((path) => path.startsWith('/assets/')).length).toBeGreaterThan(0)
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
    await until(() => tabs(page), ['Budget', 'Budget note (changed)'])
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
    await raises(page, 'B2:C2')
    await toCell(page, 'E5')
    await page.keyboard.type('still')
    await gate.pass()
    await page.getByText('went up by 10%').waitFor()
    await page.keyboard.type(' here')
    await page.keyboard.press('Enter')
    await saved(page)
    expect(await cellsOf(nia, id, 'Sheet1!B2:E5')).toEqual([
      [1320, 1485, null, null],
      [-800, -870, null, null],
      [520, 615, null, null],
      [null, null, null, 'still here'],
    ])
    await context.close()
  })
  it('U03 T22 raises every number that the person selected, also far down, keeps every digit, and leaves text and formulas alone', async () => {
    const { page, context } = await opens(),
      rows = 1_200
    await builds(page)
    const id = await newest('spreadsheet')
    await nia.edit(id, [
      { edit: 'setStyle', range: 'H1:H1200', numberFormat: '@' },
      {
        edit: 'setCells',
        at: 'Sheet1!G1',
        values: Array.from({ length: rows }, (_, row) => [row === 0 ? 0.0123 : row === 1 ? '=G1*2' : 100, 'as it is']),
      },
    ])
    await raises(page, `G1:H${rows}`)
    await gate.pass()
    await page.getByText('went up by 10%').waitFor()
    await page.getByText('1199 numbers changed by 10%').waitFor()
    expect(await cellsOf(nia, id, 'Sheet1!G1:H3')).toEqual([
      [0.01353, 'as it is'],
      [0.02706, 'as it is'],
      [110, 'as it is'],
    ])
    expect(await cellsOf(nia, id, `Sheet1!G${rows}:H${rows}`)).toEqual([[110, 'as it is']])
    await context.close()
  })
  it('U03 U04 says when an agent stops halfway, and still takes back what it did', async () => {
    const { page, context } = await opens()
    await page.getByRole('button', { name: 'Build the budget' }).click()
    await page.getByRole('grid').waitFor()
    const id = await newest('spreadsheet')
    site.hostApp.ends('agents')
    await gate.pass()
    await page.getByText('The agent stopped halfway').waitFor()
    await page.getByRole('button', { name: 'Undo all of this' }).click()
    await page.getByRole('button', { name: 'Yes, go ahead' }).click()
    await page.getByText('All of this is undone').waitFor()
    await page.getByText('This file is in the bin').waitFor()
    expect(await newest('spreadsheet')).not.toBe(id)
    await context.close()
  })
  it('U04 leads the person to a review when they have changed one of the cells since', async () => {
    const { page, context } = await opens()
    await builds(page)
    const id = await newest('spreadsheet')
    await raises(page, 'B2:C2')
    await gate.pass()
    await page.getByText('went up by 10%').waitFor()
    await page.getByRole('gridcell', { name: '1485', exact: true }).waitFor()
    await toCell(page, 'C2')
    await page.keyboard.type('2000')
    await page.keyboard.press('Enter')
    await until(() => cellsOf(nia, id, 'Sheet1!C2'), [[2000]])
    await page.getByRole('button', { name: 'Undo all of this' }).last().click()
    await page.getByText('Somebody has worked on this since').waitFor()
    const clash = page.locator('.ao-clashes > li').first()
    await clash.getByText('2000').waitFor()
    expect(await clash.innerText()).toContain('1350')
    expect(await clash.innerText()).toMatch(/Changed in the file by Nia/)
    expect(await cellsOf(nia, id, 'Sheet1!B2:C2')).toEqual([[1320, 2000]])
    await context.close()
  })
  it('U05 sends a cell, a range or nothing with a message, and the answer lands right after a row was inserted above', async () => {
    const { page, context } = await opens()
    await ask(page, 'Raise it by 10%')
    await page.getByText('Select some numbers in a spreadsheet first').waitFor()
    await ask(page, 'Build the budget')
    await gate.pass()
    await gate.pass()
    await page.getByText('are ready').waitFor()
    await page.getByRole('grid').waitFor()
    const id = await newest('spreadsheet'),
      about = page.locator('.about')
    await toCell(page, 'B3')
    await until(() => about.innerText(), expect.stringContaining('Sheet1!B3'))
    await toCell(page, 'B2:C2')
    await until(() => about.innerText(), expect.stringContaining('Sheet1!B2:C2'))
    await ask(page, 'Raise it by 10%')
    await toCell(page, 'A4')
    await nia.edit(id, [{ edit: 'insertRows', before: 'Sheet1!2', values: [['New', 5, 6]] }])
    await gate.pass()
    await page.getByText('went up by 10%').waitFor()
    expect(await cellsOf(nia, id, 'Sheet1!A2:C4')).toEqual([
      ['New', 5, 6],
      ['Revenue', 1320, 1485],
      ['Costs', -800, -870],
    ])
    await page.getByRole('button', { name: 'Send without the selection' }).click()
    await ask(page, 'Raise it by 10%')
    await until(() => page.getByText('Select some numbers in a spreadsheet first').count(), 2)
    await context.close()
  })
  it('U06 keeps typing, undo, Escape and Tab in the chat or in the file, wherever the person is', async () => {
    const { page, context } = await opens(),
      message = page.getByLabel('Message')
    await builds(page)
    const id = await newest('spreadsheet'),
      focused = (): Promise<boolean> => message.evaluate((field) => field === document.activeElement)
    await toCell(page, 'E1')
    await page.keyboard.type('seven')
    await page.keyboard.press('Enter')
    await saved(page)
    await message.click()
    await page.keyboard.type('hello')
    expect(await focused()).toBe(true)
    await nia.edit(id, [{ edit: 'setCells', at: 'Sheet1!G1', values: [['from elsewhere']] }])
    await page.keyboard.type(' there')
    expect(await message.inputValue()).toBe('hello there')
    await page.keyboard.press('ControlOrMeta+z')
    expect(await message.inputValue()).not.toBe('hello there')
    expect(await cellsOf(nia, id, 'Sheet1!E1')).toEqual([['seven']])
    await page.keyboard.press('Escape')
    expect(await focused()).toBe(true)
    await message.fill('')
    await toCell(page, 'E1')
    await page.keyboard.press('ControlOrMeta+c')
    await message.click()
    await page.keyboard.press('ControlOrMeta+v')
    expect((await message.inputValue()).trim()).toBe('seven')
    await message.fill('from the chat')
    await page.keyboard.press('ControlOrMeta+a')
    await page.keyboard.press('ControlOrMeta+c')
    await toCell(page, 'E2')
    await page.keyboard.press('ControlOrMeta+v')
    await until(() => cellsOf(nia, id, 'Sheet1!E1:E2'), [['seven'], ['from the chat']])
    await page.keyboard.press('ControlOrMeta+z')
    await until(() => cellsOf(nia, id, 'Sheet1!E1:E2'), [['seven'], [null]])
    expect(await message.inputValue()).toBe('from the chat')
    await page.keyboard.press('Tab')
    await until(() => page.getByLabel('Go to a cell or a name').inputValue(), 'F2')
    await context.close()
  })
})
