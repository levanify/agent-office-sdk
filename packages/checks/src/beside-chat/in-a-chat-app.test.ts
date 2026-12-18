import type { Page } from 'playwright-core'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { agentOf, idIn, type Caller } from '../server/test-office.ts'
import { chatHost } from './chat-host.ts'
import { until } from './hands.ts'
import { Site, type Size } from './site.ts'

const Answer = z.object({ result: z.record(z.string(), z.unknown()) }), Contents = z.object({ contents: z.array(z.object({ text: z.string() })).length(1) }), Tools = z.object({ tools: z.array(z.looseObject({ name: z.string(), _meta: z.looseObject({ ui: z.looseObject({ resourceUri: z.string() }) }).optional() })) })
const Text = z.object({ content: z.array(z.looseObject({ type: z.string(), text: z.string().optional() })), structuredContent: z.record(z.string(), z.unknown()) }), Sizes = z.array(z.object({ width: z.number(), height: z.number() }))
const every = { openLinks: {}, serverTools: {} }, wide: Size = { width: 900, height: 900 }, small: Size = { width: 340, height: 700 }

describe('a file shown inside a chat app', () => {
  let site: Site, boss: Caller, agent: Caller, sheet: string, deck: string, html: string
  const mcp = async (method: string, params: unknown): Promise<Readonly<Record<string, unknown>>> => {
    const reply = await fetch(`${site.address}/mcp`, { method: 'POST', headers: { 'content-type': 'application/json', accept: 'application/json, text/event-stream', authorization: `Bearer ${agent.key}` }, body: JSON.stringify({ jsonrpc: '2.0', id: 1, method, params }) })
    return Answer.parse(await reply.json()).result
  }
  const opens = (id: string) => mcp('tools/call', { name: 'open', arguments: { id } })
  const shows = async (id: string, capabilities: object = every, context: object = { theme: 'light' }, size = wide, cancelled = false) => {
    const window = await site.window(size), { page } = window, asked: string[] = []
    page.on('request', (request) => { if (/^(http|ws)/.test(request.url()) && request.url() !== 'http://chat.test/') asked.push(request.url()) })
    await page.exposeFunction('callServer', (params: unknown) => mcp('tools/call', params))
    await page.route('http://chat.test/', (route) => route.fulfill({ contentType: 'text/html', body: chatHost }))
    await page.goto('http://chat.test/')
    await page.evaluate(`show(${JSON.stringify({ html, capabilities, context, input: { id }, result: await opens(id), cancelled })})`)
    return { ...window, asked, view: page.frameLocator('#view') }
  }
  const host = (page: Page, what: string): Promise<unknown> => page.evaluate(`host.${what}`)
  const tells = (page: Page, message: object): Promise<unknown> => page.evaluate(`tell(${JSON.stringify(message)})`)
  const shown = (page: Page): Promise<number> => page.locator('#view').evaluate((frame) => Math.round(frame.getBoundingClientRect().height))
  beforeAll(async () => {
    site = await Site.open()
    boss = (await site.found()).boss
    agent = await agentOf(boss)
    sheet = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Budget' }))
    await boss.edit(sheet, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['Revenue', 100], ['Costs', -60]] }])
    deck = idIn(await boss.do('create', { type: 'deck', title: 'Board' }))
    await boss.edit(deck, [{ edit: 'addSlide', layout: 'Title and Content' }, { edit: 'addSlide', layout: 'Title and Content' }])
    const tools = Tools.parse(await mcp('tools/list', {})).tools, address = tools.find(({ name }) => name === 'open')?._meta?.ui.resourceUri
    html = Contents.parse(await mcp('resources/read', { uri: address })).contents[0]?.text ?? ''
  }, 240_000)
  afterAll(async () => { await site.close() })

  it('T22 shows a page of a file, turns to the next one, and opens the file, without any network of its own', async () => {
    const { page, context, view, asked, problems } = await shows(deck)
    await view.getByRole('img', { name: 'Board, page 1' }).waitFor()
    await view.getByRole('button', { name: 'Page after' }).click()
    await view.getByRole('img', { name: 'Board, page 2' }).waitFor()
    await view.getByRole('button', { name: 'Page before' }).click()
    await view.getByRole('img', { name: 'Board, page 1' }).waitFor()
    await view.getByRole('button', { name: 'Open' }).click()
    await until(() => host(page, 'opened'), [expect.stringContaining(deck)])
    expect(asked).toEqual([])
    expect(problems).toEqual([])
    await context.close()
  })
  it('T22 follows the light and dark of the chat, also while it is open, and takes the height that it needs', async () => {
    const { page, context, view } = await shows(sheet, every, { theme: 'dark', containerDimensions: { maxWidth: 876, maxHeight: 4000 } })
    await view.getByRole('img', { name: 'Budget, page 1' }).waitFor()
    const look = () => view.locator('body').evaluate((body) => getComputedStyle(body).backgroundColor)
    expect(await look()).toBe('rgb(29, 35, 42)')
    await until(async () => await shown(page) > 300, true)
    const tall = await shown(page)
    await tells(page, { method: 'ui/notifications/host-context-changed', params: { theme: 'light', styles: { variables: { '--color-text-primary': 'rgb(1, 2, 3)' } } } })
    await until(look, 'rgb(255, 255, 255)')
    expect(await view.locator('body').evaluate((body) => getComputedStyle(body).color)).toBe('rgb(1, 2, 3)')
    await page.setViewportSize(small)
    await until(async () => await shown(page) < tall, true)
    expect(await view.locator('html').evaluate((all) => all.scrollWidth <= innerWidth)).toBe(true)
    await context.close()
  })
  it('T22 stays inside a small fixed place and scrolls there', async () => {
    const { page, context, view } = await shows(sheet, every, { theme: 'light', containerDimensions: { width: 316, height: 220 } }, small)
    await view.getByRole('img', { name: 'Budget, page 1' }).waitFor()
    expect(await shown(page)).toBe(220)
    expect(await view.getByRole('button').allInnerTexts()).toEqual(['Open'])
    expect(await view.locator('main').evaluate((main) => main.scrollHeight > main.clientHeight)).toBe(true)
    expect(await view.locator('html').evaluate((all) => all.scrollHeight <= innerHeight)).toBe(true)
    await context.close()
  })
  it('T22 says what it cannot do in a chat app that supports only a part, and gives the address instead', async () => {
    const none = await shows(sheet, {})
    await none.view.getByText('This app does not show files here').waitFor()
    await none.view.getByText(`${site.address}/`).waitFor()
    expect(await none.view.getByRole('button', { name: 'Open' }).count()).toBe(0)
    expect(await host(none.page, 'heard')).not.toContain('tools/call')
    await none.context.close()
    const noLinks = await shows(deck, { serverTools: {} })
    await noLinks.view.getByRole('img', { name: 'Board, page 1' }).waitFor()
    expect(await noLinks.view.getByText(`${site.address}/`).isVisible()).toBe(true)
    await noLinks.context.close()
  })
  it('T22 says so when the person stopped it, and goes away in order', async () => {
    const { page, context, view } = await shows(sheet, every, { theme: 'light' }, wide, true)
    await view.getByText('This was stopped').waitFor()
    await tells(page, { id: 'bye', method: 'ui/resource-teardown', params: { reason: 'The chat is closed' } })
    await until(() => host(page, 'answers'), ['bye'])
    expect(Sizes.parse(await host(page, 'sizes')).every(({ height }) => height > 0 && height < 400)).toBe(true)
    await context.close()
  })
  it('T22 gives a chat app without any of this the link in words, and a file of somebody else nothing', async () => {
    const { content, structuredContent } = Text.parse(await opens(sheet)), url = z.string().parse(structuredContent['url'])
    expect(content.map(({ text }) => text).join()).toContain(url)
    const { page, context } = await site.as(boss, url.slice(site.address.length))
    await page.getByRole('grid').waitFor()
    await context.close()
    const hidden = await shows('a_0000000000000000')
    expect(await hidden.view.locator('#shown').innerText()).not.toContain('Opening')
    expect(await hidden.view.getByRole('img').count()).toBe(0)
    await hidden.context.close()
  })
})
