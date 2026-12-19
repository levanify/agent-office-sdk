import { scheduler } from 'node:timers/promises'
import type { Page } from 'playwright-core'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { hasManyFiles } from '../beside-chat/has-many-files.ts'
import { Site } from '../beside-chat/site.ts'

describe('how fast a workspace with 50,000 files opens', () => {
  let site: Site
  const row = (page: Page, name: string) => page.getByRole('main').getByRole('button', { name, exact: true })
  beforeAll(async () => { site = await Site.open(); await site.found(); await hasManyFiles(site) }, 240_000)
  afterAll(async () => { await site.close() })

  it('G07 opens in under a second, and one of its folders in a tenth of a second', async () => {
    const { acme } = site, { page, context } = await site.as(acme.boss), times: number[] = []
    await page.getByRole('button', { name: 'Open Shared' }).waitFor()
    const openings: number[] = []
    for (let time = 0; time < 3; time++) {
      const began = Date.now()
      await page.goto(`${site.address}/folders/${acme.shared}`)
      await row(page, 'Folder 099').waitFor()
      openings.push(Date.now() - began)
    }
    const opened = Math.min(...openings)
    for (const name of ['Folder 011', 'Folder 012', 'Folder 013', 'Folder 014', 'Folder 015']) {
      const there = row(page, name)
      await there.hover()
      await scheduler.wait(400)
      const from = await there.evaluate((button: HTMLElement) => { const at = performance.now(); button.click(); return at })
      const shown = await page.waitForFunction((title) => document.querySelector('.ao-crumbs')?.textContent.includes(title) === true && document.querySelectorAll('.ao-row-name').length > 400 ? performance.now() : 0, name)
      times.push(await shown.jsonValue() - from)
      await page.getByRole('main').getByRole('button', { name: 'Shared', exact: true }).click()
      await row(page, 'Folder 099').waitFor()
    }
    process.stdout.write(`The workspace opened in ${opened} ms, folders with 505 files in ${times.map((time) => Math.round(time)).join(', ')} ms\n`)
    expect(opened).toBeLessThan(1_000)
    expect(Math.min(...times)).toBeLessThan(100)
    await context.close()
  }, 60_000)
})
