import { expect, it } from 'vitest'
import { idIn, agentOf } from '../server/test-office.ts'
import { overHttp } from '../server/over-http.ts'
import { overMcp } from '../server/over-mcp.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

async function show(site: Site) {
  const { boss, shared } = await site.found()
  const id = idIn(await boss.do('create', { type: 'deck', title: 'Quarterly review', in: shared }))
  const auth = await agentOf(boss),
    http = overHttp(auth, site.address).caller,
    mcp = overMcp(auth, site.address)
  for (let i = 0; i < 4; i++) await http.edit(id, [{ edit: 'addSlide', where: 'end', layout: 'Blank' }])
  const first = 'Slide 1/Report'
  await http.edit(id, [
    {
      edit: 'addShape',
      slide: 'Slide 1',
      kind: 'rect',
      text: 'Open details now',
      name: 'Report',
      position: { x: 120, y: 90, width: 350, height: 100 },
    },
    {
      edit: 'addShape',
      slide: 'Slide 1',
      kind: 'rect',
      text: 'Website',
      name: 'Site',
      position: { x: 130, y: 260, width: 200, height: 100 },
    },
  ])
  const words = { edit: 'setHyperlink', at: first, part: { find: 'details' } },
    address = new URL('/public-link', site.address).href
  await mcp.edit(id, [
    { edit: 'setHyperlink', at: first, whole: true, to: 'Slide 4' },
    { ...words, to: 'Slide 3' },
    { edit: 'setHyperlink', at: 'Slide 1/Site', whole: true, to: address },
  ])
  const { page, context } = await site.as(boss, '/files/' + id)
  await page.getByRole('button', { name: 'Present', exact: true }).click({ timeout: 8000 })
  const slide = (number: number) => page.getByRole('document', { name: 'Slide ' + number, exact: true })
  await slide(1).waitFor({ timeout: 8000 })
  return { page, context, slide, address, change: async (to: string | null) => mcp.edit(id, [{ ...words, to }]) }
}
const announced = {
  announced: {
    'edit deck addSlide': '2026-12-20',
    'edit deck addShape': '2026-12-20',
    'edit deck setHyperlink': '2026-12-20',
  },
  able: {},
}
it('D07 follows a linked word over its whole shape during playback and tracks a changed destination [cap:SL-36] [cap:CMD-DECK-SET-HYPERLINK]', async () => {
  const site = await Site.open({ announced })
  try {
    const { page, slide, change } = await show(site)
    const target = (n: number) => slide(1).getByRole('link', { name: 'Go to slide ' + n, exact: true })
    expect(await target(3).count()).toBe(1)
    const text = await target(3).boundingBox(),
      shape = await target(4).boundingBox()
    if (text === null || shape === null) throw new Error('Missing link bounds')
    expect(text.width).toBeGreaterThan(0)
    expect(text.width).toBeLessThan(shape.width)
    expect(text.x).toBeGreaterThan(shape.x)
    expect(text.x + text.width).toBeLessThan(shape.x + shape.width)
    await page.mouse.click(text.x + text.width / 2, text.y + text.height / 2)
    await slide(3).waitFor({ timeout: 8000 })
    await page.keyboard.press('Home')
    await target(4).focus()
    await page.keyboard.press('Enter')
    await slide(4).waitFor({ timeout: 8000 })
    await page.keyboard.press('Home')
    await change('Slide 2')
    await until(() => target(2).count(), 1, 10)
    expect(await target(3).count()).toBe(0)
    await change(null)
    await until(() => target(2).count(), 0, 10)
    await page.mouse.click(text.x + text.width / 2, text.y + text.height / 2)
    await slide(4).waitFor({ timeout: 8000 })
    expect(await slide(4).getByRole('link').count()).toBe(0)
  } finally {
    await site.close()
  }
}, 90000)
it('D07 opens an explicitly clicked web link without referrer or opener and keeps ordinary advance outside links [cap:SL-36] [cap:CMD-DECK-SET-HYPERLINK]', async () => {
  const site = await Site.open({ announced })
  try {
    const { page, context, slide, address } = await show(site)
    const web = slide(1).getByRole('link', { name: address, exact: true })
    expect(await web.count()).toBe(1)
    await page.keyboard.press('b')
    expect(await slide(1).getByRole('link').count()).toBe(0)
    await page.keyboard.press('b')
    await web.waitFor({ timeout: 8000 })
    await context.route(address, (route) =>
      route.fulfill({ status: 200, contentType: 'text/html', body: '<title>Local report</title>' }),
    )
    const [opened] = await Promise.all([context.waitForEvent('page', { timeout: 8000 }), web.click({ timeout: 8000 })])
    await opened.waitForLoadState('domcontentloaded')
    expect(opened.url()).toBe(address)
    expect(await opened.evaluate(() => [window.opener === null, document.referrer])).toEqual([true, ''])
    await opened.close()
    expect(await slide(1).isVisible()).toBe(true)
    await slide(1).click({ position: { x: 8, y: 8 } })
    await slide(2).waitFor({ timeout: 8000 })
    expect(await slide(2).getByRole('link').count()).toBe(0)
  } finally {
    await site.close()
  }
}, 90000)
