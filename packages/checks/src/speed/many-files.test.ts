import type { Page } from 'playwright-core'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { hasManyFiles } from '../beside-chat/has-many-files.ts'
import { Site } from '../beside-chat/site.ts'

const whileSomebodyLooks = 1_000
describe('how fast a workspace with 50,000 files opens', () => {
  let site: Site
  const row = (page: Page, name: string) => page.getByRole('main').getByRole('button', { name, exact: true })
  beforeAll(async () => { site = await Site.open(); await site.found(); await hasManyFiles(site) }, 240_000)
  afterAll(async () => { await site.close() })

  const filled = (page: Page, name: string) => page.waitForFunction((title) => document.querySelector('.ao-crumbs')?.textContent.includes(title) === true && ([...document.querySelectorAll('.ao-row-name')].at(-1)?.getBoundingClientRect().bottom ?? 0) > window.innerHeight ? performance.now() : 0, name)
  const whole = (page: Page) => page.waitForFunction(() => document.querySelectorAll('.ao-row-name').length > 400 ? performance.now() : 0)
  const says = (times: readonly number[]): string => times.map((time) => Math.round(time)).join(', ')
  it('G07 opens in under a second, the first time too', async () => {
    const { acme } = site, times: number[] = []
    for (let time = 0; time < 5; time++) {
      const { page, context } = await site.as(acme.boss), began = Date.now()
      await page.goto(`${site.address}/folders/${acme.shared}`)
      await row(page, 'Folder 099').waitFor()
      times.push(Date.now() - began)
      await context.close()
    }
    process.stdout.write(`The workspace opened in ${says(times)} ms, each time in a new browser window\n`)
    expect(Math.max(...times)).toBeLessThan(1_000)
  }, 120_000)
  it('G07 opens a folder that nobody opened before in a tenth of a second, with one press and with the keyboard', async () => {
    const { acme } = site, { page, context } = await site.as(acme.boss), by: Record<'mouse' | 'keyboard', readonly number[]> = { mouse: [], keyboard: [] }, untilTheLast: number[] = []
    await page.goto(`${site.address}/folders/${acme.shared}`)
    for (const [i, number] of Array.from({ length: 20 }, (_, n) => n + 11).entries()) {
      const name = `Folder ${String(number).padStart(3, '0')}`, there = row(page, name), way = i % 2 === 0 ? 'mouse' : 'keyboard'
      await there.scrollIntoViewIfNeeded()
      if (way === 'keyboard') await there.focus()
      const { x, y } = await there.evaluate((button: HTMLElement) => { const box = button.getBoundingClientRect(); return { x: box.x + 10, y: box.y + 5 } }), from = await page.evaluate(() => performance.now())
      if (way === 'mouse') await page.mouse.click(x, y); else await page.keyboard.press('Enter')
      by[way] = [...by[way], await (await filled(page, name)).jsonValue() - from]
      untilTheLast.push(await (await whole(page)).jsonValue() - from)
      await page.getByRole('main').getByRole('button', { name: 'Shared', exact: true }).click()
      await page.waitForTimeout(whileSomebodyLooks)
    }
    process.stdout.write(`A folder with 505 files, with the mouse ${says(by.mouse)} ms, with the keyboard ${says(by.keyboard)} ms, and down to the last row ${says(untilTheLast)} ms\n`)
    const all = [...by.mouse, ...by.keyboard]
    expect(all).toHaveLength(20)
    expect(Math.max(...all)).toBeLessThan(100)
    expect(Math.max(...untilTheLast)).toBeLessThan(300)
    await context.close()
  }, 180_000)
})
