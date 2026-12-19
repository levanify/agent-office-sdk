import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Page } from 'playwright-core'
import { scheduler } from 'node:timers/promises'
import { gzipSync } from 'node:zlib'
import { idIn, type Caller } from '../server/test-office.ts'
import { builtPage } from './built-pages.ts'
import { saved, until } from './hands.ts'
import { Site } from './site.ts'

const chatPage = await builtPage('chat')
interface Loads { readonly code: number; readonly fonts: readonly string[] }
type Edit = Readonly<Record<string, unknown>>
interface Kind { readonly type: 'spreadsheet' | 'deck' | 'document'; readonly words: readonly Edit[]; readonly otherFont: Edit; readonly picture: string }
const kinds: readonly Kind[] = [
  { type: 'spreadsheet', words: [{ edit: 'setCells', at: 'Sheet1!B2', values: [['Wide words iii WWW'], ['Second line of it']] }], otherFont: { edit: 'setStyle', range: 'Sheet1!B2:B3', font: { name: 'Courier New' } }, picture: '.ao-grid-picture' },
  { type: 'deck', words: [{ edit: 'addSlide', layout: 'Title Slide', title: 'Wide words iii WWW' }], otherFont: { edit: 'setTextStyle', at: 'Slide 1/Title 1', style: { font: 'Courier New' } }, picture: '.ao-slide-stage, canvas' },
  { type: 'document', words: [{ edit: 'setText', at: 'paragraph 1', text: 'Wide words iii WWW, and a second line of it to follow' }], otherFont: { edit: 'setTextStyle', at: 'paragraph 1', style: { font: 'Courier New' } }, picture: 'canvas' },
]
async function watched(page: Page): Promise<() => Promise<Loads>> {
  const code: Promise<number>[] = [], fonts: string[] = []
  page.on('response', (answer) => {
    const { pathname } = new URL(answer.url())
    if (pathname.endsWith('.js') && answer.ok()) code.push(answer.body().then((bytes) => gzipSync(bytes).length))
    if (pathname.startsWith('/fonts/')) fonts.push(pathname.slice(7))
  })
  return async () => ({ code: (await Promise.all(code)).reduce((sum, size) => sum + size, 0), fonts: [...fonts] })
}

async function codeBeforeTheWorkspace(address: string): Promise<number> {
  const html = await (await fetch(address)).text(), names = [...new Set([...html.matchAll(/(?:src|href)="(\/assets\/[^"]+\.js)"/g)].flatMap(([, name]) => name ?? []))]
  const sizes = await Promise.all(names.map(async (name) => gzipSync(new Uint8Array(await (await fetch(`${address}${name}`)).arrayBuffer())).length))
  return sizes.reduce((sum, size) => sum + size, 0)
}

describe('what a page loads, and when', () => {
  let site: Site, address: string
  beforeAll(async () => {
    site = await Site.open()
    await site.found()
    address = await site.chat(chatPage, () => scheduler.wait(800))
  }, 240_000)
  afterAll(async () => { await site.close() })
  const makes = async (who: Caller, { type, words }: Kind, title: string): Promise<string> => { const id = idIn(await who.do('create', { type, title })); await who.edit(id, words); return id }

  it('U09 loads the chat first, a spreadsheet when one opens, and a deck when one opens', async () => {
    const { page, context, problems } = await site.window(), loads = await watched(page)
    await page.addInitScript(() => { const name = 'data-moved'; new PerformanceObserver((list) => { for (const entry of list.getEntries()) if ('value' in entry && 'hadRecentInput' in entry && entry.hadRecentInput === false) document.documentElement.setAttribute(name, String(Number(document.documentElement.getAttribute(name)) + Number(entry.value))) }).observe({ type: 'layout-shift', buffered: true }) })
    await page.route('**/assets/*.js', async (route) => { await scheduler.wait(650); await route.continue() })
    await page.goto(address)
    await page.getByText('Nothing in here yet').waitFor()
    const chat = await loads()
    await page.getByRole('button', { name: 'Build the budget' }).click()
    await page.getByText('are ready').waitFor({ timeout: 60_000 })
    await page.getByRole('grid').waitFor()
    await saved(page)
    await until(async () => (await loads()).fonts.length > 0, true)
    const withSheet = await loads()
    await page.getByRole('navigation', { name: 'Open files' }).getByText('Budget slides').click()
    await page.getByRole('textbox', { name: /Slide 1|Title/ }).waitFor()
    await saved(page)
    const withDeck = await loads()
    expect(chat.fonts).toEqual([])
    expect(await codeBeforeTheWorkspace(address)).toBeLessThan(110_000)
    expect(chat.code).toBeLessThan(185_000)
    expect(withSheet.fonts.length).toBeGreaterThan(0)
    expect(withSheet.fonts.length).toBeLessThanOrEqual(3)
    expect(withSheet.code).toBeGreaterThan(chat.code)
    expect(withDeck.code).toBeGreaterThan(withSheet.code)
    expect(Number(await page.locator('html').getAttribute('data-moved'))).toBe(0)
    expect(problems.filter((problem) => !problem.includes('401'))).toEqual([])
    await context.close()
  })
  it.each(kinds)('U09 does not say that a $type is offline while its live connection is still on the way, and says so when it is lost', async (kind) => {
    const boss = site.acme.boss.on(site.office), id = await makes(boss, kind, `Line ${kind.type}`), { page, context } = await site.as(boss, '/bin'), waiting = { open: (): void => undefined }, opens = new Promise<void>((go) => { waiting.open = go })
    await page.routeWebSocket(/\/live$/, async (line) => { await opens; line.connectToServer() })
    await page.goto(`${site.address}/files/${id}`)
    const word = page.locator('.ao-status-word').first(), editor = page.locator('.ao-status')
    await editor.waitFor()
    expect(await word.innerText()).not.toContain('Offline')
    waiting.open()
    await saved(page)
    expect(await word.innerText()).toBe('Ready')
    await page.routeWebSocket(/\/live$/, (line) => line.close())
    await context.setOffline(true)
    await until(async () => (await word.innerText()).startsWith('Offline'), true)
    await context.close()
  })
  it.each(kinds)('U09 looks right when a font arrives late in a $type, the same as when it is opened again', async (kind) => {
    const boss = site.acme.boss.on(site.office), id = await makes(boss, kind, `Fonts ${kind.type}`), late = await site.as(boss, '/bin'), { page } = late, waiting = { open: (): void => undefined }
    const arrives = new Promise<void>((go) => { waiting.open = go }), asked: string[] = []
    await page.route('**/fonts/LiberationMono*', async (route) => { asked.push(route.request().url()); await arrives; await route.continue() })
    await page.goto(`${site.address}/files/${id}`)
    await saved(page)
    const pictureOn = (shown: Page): Promise<Buffer> => shown.locator(kind.picture).first().screenshot(), first = await pictureOn(page)
    expect(asked).toEqual([])
    await boss.edit(id, [kind.otherFont])
    await until(() => Promise.resolve(asked.length > 0), true)
    await saved(page)
    waiting.open()
    const again = await site.as(boss, '/bin')
    await again.page.goto(`${site.address}/files/${id}`)
    await saved(again.page)
    await until(async () => { const right = await pictureOn(again.page); return !right.equals(first) && right.equals(await pictureOn(page)) }, true)
    await late.context.close()
    await again.context.close()
  })
})
