import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Page } from 'playwright-core'
import { holderOf, idIn, type Caller } from '../server/test-office.ts'
import { builtPage } from './built-pages.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site, type Size, type Window as Opened } from './site.ts'

const chatPage = await builtPage('chat-while-developing')
const hostile = `
  html { color-scheme: dark; font-size: 30px; } body { line-height: 3; color: #fff; background: #000; text-align: center; letter-spacing: 4px; text-transform: uppercase; font: italic 700 22px/2 serif; word-spacing: 9px; }
  * { box-sizing: content-box; text-indent: 12px; } button, input, select, textarea { padding: 20px; border: 5px solid lime; border-radius: 20px; background: red; color: yellow; font: 30px serif; text-transform: uppercase; box-shadow: 0 0 9px red; min-height: 60px; }
  h1, h2, h3, p, ul, li, form, label { margin: 40px; padding: 30px; list-style: square; } svg, canvas, img { border: 3px solid red; opacity: .4; } a { color: red; } header, nav, main, section, aside { display: block; padding: 50px; background: purple; } button:hover { background: orange; }`
const looks = [
  'display',
  'width',
  'height',
  'color',
  'background-color',
  'font',
  'letter-spacing',
  'word-spacing',
  'text-transform',
  'text-align',
  'text-indent',
  'padding',
  'margin',
  'border',
  'border-radius',
  'box-shadow',
  'opacity',
  'list-style',
] as const
const looksOf = (page: Page): Promise<readonly string[]> =>
  page.locator('.ao-office *:not(.ao-unseen *)').evaluateAll(
    (all, names) =>
      all
        .filter((one) => one.closest('svg') === null || one.tagName === 'svg')
        .map((one) => {
          const its = getComputedStyle(one)
          return `${one.tagName} ${one.getAttribute('class') ?? ''} ${names.map((name) => its.getPropertyValue(name)).join(' | ')}`
        }),
    looks,
  )

describe('the workspace in a page of somebody else', () => {
  let site: Site, address: string, nia: Caller, sheet: string
  const opens = async (size?: Size, path = ''): Promise<Opened> => {
    const made = await site.window(size)
    await made.page.goto(address + path)
    await made.page.getByLabel('Message').first().waitFor()
    return made
  }
  const files = async (page: Page, title = 'Budget'): Promise<void> => {
    await page.getByRole('button', { name: title, exact: true }).click()
    await page.getByRole('grid').waitFor()
  }
  const said = (window: Opened): readonly string[] => window.problems.filter((problem) => !problem.includes('401'))
  beforeAll(async () => {
    site = await Site.open()
    await site.found()
    address = await site.chat(chatPage)
    nia = holderOf(site.office, await (await fetch(`${address}/office-token`, { method: 'POST' })).text())
    sheet = idIn(await nia.do('create', { type: 'spreadsheet', title: 'Budget' }))
    await nia.edit(sheet, [
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Revenue', 100],
          ['Costs', -60],
        ],
      },
    ])
  }, 240_000)
  afterAll(async () => {
    await site.close()
  })

  it('U07 looks the same when the page around it has loud styles and is dark', async () => {
    const window = await opens(),
      { page, context } = window
    await files(page)
    await page.getByRole('button', { name: 'Comments' }).click()
    await saved(page)
    let before: readonly string[] = []
    await until(async () => {
      const was = before
      before = await looksOf(page)
      return before.length > 100 && was.join() === before.join()
    }, true)
    await page.addStyleTag({ content: hostile.replaceAll('body', '.beside') })
    expect(before.length).toBeGreaterThan(100)
    await until(async () => (await looksOf(page)).filter((look, at) => look !== before[at]), [])
    expect(said(window)).toEqual([])
    await context.close()
  })
  it('U07 leaves the scrolling of the page alone, works twice on one page, and in strict mode', async () => {
    const window = await site.window(),
      { page, context } = window
    await page.addInitScript({
      content:
        "document.addEventListener('readystatechange', () => { const place = document.querySelector('.page'); if (document.readyState === 'interactive') place.after(place.cloneNode()) })",
    })
    await page.goto(`${address}/`)
    const [first, second] = [page.locator('.page').nth(0), page.locator('.page').nth(1)]
    for (const one of [first, second]) {
      await one.getByRole('button', { name: 'Budget', exact: true }).click()
      await one.getByRole('grid').waitFor()
    }
    await second.getByRole('button', { name: 'Insert and delete' }).click()
    expect(await second.locator(':popover-open').count()).toBe(1)
    expect(await first.locator(':popover-open').count()).toBe(0)
    await page.keyboard.press('Escape')
    await page.evaluate(() => {
      globalThis.scrollTo(0, 0)
    })
    await page.mouse.move(800, 500)
    await page.mouse.wheel(0, 400)
    await page.mouse.wheel(0, 400)
    expect(await page.evaluate(() => globalThis.scrollY)).toBe(0)
    await first.getByLabel('Chat').hover()
    await page.mouse.wheel(0, 300)
    await until(() => page.evaluate(() => globalThis.scrollY), 300)
    const box = first.getByLabel('Go to a cell or a name')
    await box.fill('D1')
    await box.press('Enter')
    await page.keyboard.type('one')
    await page.keyboard.press('Enter')
    await until(() => second.getByLabel('Go to a cell or a name').inputValue(), expect.not.stringMatching('D2'))
    await until(() => cellsOf(nia, sheet, 'Sheet1!D1'), [['one']])
    expect(said(window)).toEqual([])
    await context.close()
  })
  it('U01 U07 works in another site with a token and a strict content policy, in a panel of 360 pixels', async () => {
    const window = await opens({ width: 360, height: 760 }),
      { page, context } = window,
      policy = (await page.request.get(address)).headers()['content-security-policy']
    expect(policy).toMatch(/default-src 'self'/)
    expect(new URL(address).origin).not.toBe(site.address)
    await files(page)
    await toCell(page, 'E1')
    await page.keyboard.type('narrow')
    await page.keyboard.press('Enter')
    await until(() => cellsOf(nia, sheet, 'Sheet1!E1'), [['narrow']])
    expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBe(360)
    await page.getByRole('button', { name: 'History' }).click()
    const covered = await page.locator('.ao-file-body > .ao-panel').evaluate((panel) => {
      const box = panel.getBoundingClientRect()
      return Array.from({ length: 20 }, (_, n) =>
        document.elementFromPoint(box.right - 60, box.top + ((box.height - 4) * n) / 19 + 2),
      ).filter((one) => !panel.contains(one)).length
    })
    expect(covered).toBe(0)
    expect(await context.cookies()).toEqual([])
    expect(said(window)).toEqual([])
    await context.close()
  })
  it('U08 keeps what a person types while the server starts again, and saves it after', async () => {
    const { page, context } = await opens()
    await files(page)
    await toCell(page, 'F1')
    await page.keyboard.type('before and ')
    await site.stop()
    await page.keyboard.type('during')
    await page.keyboard.press('Enter')
    await page.keyboard.type('next')
    await page.keyboard.press('Enter')
    await page.getByText('2 changes waiting to be saved').waitFor()
    await site.start({ alsoFrom: [address] })
    await saved(page)
    nia = nia.on(site.office)
    expect(await cellsOf(nia, sheet, 'Sheet1!F1:F2')).toEqual([['before and during'], ['next']])
    await context.close()
  })
  it('U08 asks the page around it for a new token when the session ends, and the person notices nothing', async () => {
    const { page, context } = await opens()
    let tokens = 0
    page.on('request', (request) => {
      if (request.url().endsWith('/office-token')) tokens++
    })
    await files(page)
    await toCell(page, 'G1')
    await page.keyboard.type('half ')
    site.hostApp.ends('people')
    nia = holderOf(site.office, await (await fetch(`${address}/office-token`, { method: 'POST' })).text())
    await page.keyboard.type('and whole')
    await page.keyboard.press('Enter')
    await until(() => cellsOf(nia, sheet, 'Sheet1!G1'), [['half and whole']])
    await saved(page)
    expect(tokens).toBeGreaterThan(0)
    await context.close()
  })
  it('C07 says so when an open page is older than the server, and loads the new one at a press', async () => {
    const { page, context } = await opens()
    await page.getByRole('button', { name: 'Budget', exact: true }).waitFor()
    await page.route('**/assets/**', (route) => route.fulfill({ status: 404 }))
    await page.getByRole('button', { name: 'Budget', exact: true }).click()
    await page.getByText(/There may be a newer version/).waitFor()
    expect(await page.getByLabel('Message').isVisible()).toBe(true)
    await page.unroute('**/assets/**')
    await page.getByRole('button', { name: 'Load the page again' }).click()
    await files(page)
    await context.close()
  })
  it('C07 gives a cell free that somebody was typing in when the server was replaced, and takes it again', async () => {
    const { page, context } = await opens()
    await files(page)
    await toCell(page, 'H1')
    await page.keyboard.type('held')
    await site.stop()
    await site.start({ alsoFrom: [address] })
    nia = nia.on(site.office)
    await page.keyboard.type(' still')
    await page.keyboard.press('Enter')
    await saved(page)
    await nia.edit(sheet, [{ edit: 'setCells', at: 'Sheet1!H2', values: [['free']] }])
    expect(await cellsOf(nia, sheet, 'Sheet1!H1:H2')).toEqual([['held still'], ['free']])
    await context.close()
  })
})
