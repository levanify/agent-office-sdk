import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Page } from 'playwright-core'
import { principalOf, idIn, joins, type Caller, type Company } from '../server/test-office.ts'
import { until } from './hands.ts'
import { hasManyFiles } from './has-many-files.ts'
import { Site } from './site.ts'

describe('a workspace with 50,000 files', () => {
  let site: Site, acme: Company, boss: Caller
  const focused = (page: Page): Promise<string> =>
    page.evaluate(() => document.activeElement?.getAttribute('aria-label') ?? document.activeElement?.textContent ?? '')
  const row = (page: Page, name: string) => page.getByRole('main').getByRole('button', { name, exact: true })
  const tabTo = async (page: Page, name: string): Promise<void> => {
    for (let presses = 0; presses < 60 && (await focused(page)) !== name; presses++) await page.keyboard.press('Tab')
    expect(await focused(page)).toBe(name)
  }
  beforeAll(async () => {
    site = await Site.open()
    acme = await site.found()
    boss = acme.boss
    await hasManyFiles(site)
  }, 240_000)
  afterAll(async () => {
    await site.close()
  })

  it('G07 shows all that is shared with a person and all that is in the bin, also more than one page of it', async () => {
    const eve = await joins(site.office, acme, 'eve'),
      { ask } = site.database,
      names = async (page: Page): Promise<number> => page.locator('.ao-row-name').count()
    await ask(
      `insert into "grant" (organisation_id, id, principal, artifact_id, role) select a.organisation_id, 'g_eve' || a.id, $1, a.id, 1 from artifact a where a.id like 'a_many%' order by a.id limit 1200`,
      [await principalOf(eve)],
    )
    await ask(
      `update artifact set gone = true, gone_at = now(), folder_id = null where id in (select id from artifact where id like 'a_many%' order by id desc limit 1100)`,
    )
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
    const { page, context } = await site.as(boss),
      titles = (): Promise<readonly string[]> => page.locator('.ao-row-name').allInnerTexts()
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
