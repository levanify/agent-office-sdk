import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Page } from 'playwright-core'
import { scheduler } from 'node:timers/promises'
import { emailOf, idIn, joins, type Caller, type Company } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

describe('a workspace with 50,000 files', () => {
  let site: Site, acme: Company, boss: Caller
  const focused = (page: Page): Promise<string> => page.evaluate(() => document.activeElement?.getAttribute('aria-label') ?? document.activeElement?.textContent ?? '')
  const row = (page: Page, name: string) => page.getByRole('main').getByRole('button', { name, exact: true })
  const tabTo = async (page: Page, name: string): Promise<void> => {
    for (let presses = 0; presses < 60 && await focused(page) !== name; presses++) await page.keyboard.press('Tab')
    expect(await focused(page)).toBe(name)
  }
  beforeAll(async () => {
    site = await Site.open()
    acme = await site.found()
    boss = acme.boss
    const folder = idIn(await boss.do('create', { type: 'folder', title: 'Folder 000', in: acme.shared })), file = idIn(await boss.do('create', { type: 'spreadsheet', title: 'File 00000', in: folder }))
    await site.database.ask(`insert into folder (organisation_id, workspace_id, id, parent_id, name) select organisation_id, workspace_id, 'f_many' || n, parent_id, 'Folder ' || lpad(n::text, 3, '0') from folder, generate_series(1, 99) n where id = $1`, [folder])
    await site.database.ask(`insert into artifact (organisation_id, workspace_id, id, type, folder_id, title, made_by) select organisation_id, workspace_id, 'a_many' || n, type, 'f_many' || (n % 99 + 1), 'File ' || lpad(n::text, 5, '0'), made_by from artifact, generate_series(1, 49999) n where id = $1`, [file])
    await site.database.ask('analyze')
  }, 240_000)
  afterAll(async () => { await site.close() })

  it('G07 opens in under a second, and one of its folders in a tenth of a second', async () => {
    const { page, context } = await site.as(boss), times: number[] = []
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
  it('G07 shows all that is shared with a person and all that is in the bin, also more than one page of it', async () => {
    const eve = await joins(site.office, acme, 'eve'), { ask } = site.database, names = async (page: Page): Promise<number> => page.locator('.ao-row-name').count()
    await ask(`insert into "grant" (organisation_id, id, person_id, artifact_id, role) select a.organisation_id, 'g_eve' || a.id, p.id, a.id, 1 from artifact a, person p where a.id like 'a_many%' and p.email = $1 order by a.id limit 1200`, [emailOf(acme, 'eve')])
    await ask(`update artifact set gone = true, gone_at = now(), folder_id = null where id in (select id from artifact where id like 'a_many%' order by id desc limit 1100)`)
    const shared = await site.as(eve, '/shared')
    await until(() => names(shared.page), 1200)
    await shared.context.close()
    const bin = await site.as(boss, '/bin')
    await until(() => names(bin.page), 1100)
    expect(await bin.page.getByText('are shown').count()).toBe(0)
    await bin.context.close()
  }, 60_000)
  it('G07 is used with the keyboard alone: open a folder, rename, choose several, bring them to the bin and back', async () => {
    const folder = idIn(await boss.do('create', { type: 'folder', title: 'A folder by keyboard', in: acme.shared }))
    for (const title of ['One', 'Two', 'Three']) await boss.do('create', { type: 'spreadsheet', title, in: folder })
    const { page, context } = await site.as(boss), titles = (): Promise<readonly string[]> => page.locator('.ao-row-name').allInnerTexts()
    await page.getByRole('button', { name: 'Open Shared' }).waitFor()
    await tabTo(page, 'Shared')
    await page.keyboard.press('Enter')
    await row(page, 'A folder by keyboard').waitFor()
    await page.keyboard.press('ArrowRight')
    await until(() => page.locator('.ao-branch-name').count(), 103)
    await page.keyboard.press('ArrowDown')
    await until(() => focused(page), 'A folder by keyboard')
    await page.keyboard.press('Enter')
    await until(titles, ['One', 'Three', 'Two'])
    await tabTo(page, 'More for One')
    await page.keyboard.press('Shift+Tab')
    await page.keyboard.press('F2')
    await page.getByRole('dialog').waitFor()
    await page.keyboard.type('First')
    await page.keyboard.press('Enter')
    await until(titles, ['First', 'Three', 'Two'])
    await until(() => focused(page), 'First')
    await page.keyboard.press('Space')
    await page.keyboard.press('ArrowDown')
    await page.keyboard.press('Space')
    await page.keyboard.press('Delete')
    await page.getByRole('dialog').getByText('Three').waitFor()
    await tabTo(page, 'Yes, go ahead')
    await page.keyboard.press('Enter')
    await until(titles, ['Two'])
    await until(() => page.getByRole('dialog').count(), 0)
    await tabTo(page, 'Bin')
    await page.keyboard.press('Enter')
    await until(titles, expect.arrayContaining(['First', 'Three']))
    expect(await page.getByRole('heading', { name: 'Bin' }).count()).toBe(1)
    await context.close()
  }, 60_000)
})
