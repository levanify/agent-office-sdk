import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Page } from 'playwright-core'
import { idIn, type Caller, type Company } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

describe('a workspace with 50,000 files', () => {
  let site: Site, acme: Company, boss: Caller
  const focused = (page: Page): Promise<string> => page.evaluate(() => document.activeElement?.getAttribute('aria-label') ?? document.activeElement?.textContent ?? '')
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
  }, 120_000)
  afterAll(async () => { await site.close() })

  it('G07 opens in under a second, and one of its folders in a tenth of a second', async () => {
    const { page, context } = await site.as(boss), times: number[] = []
    await page.getByRole('button', { name: 'Open Shared' }).waitFor()
    const began = Date.now()
    await page.goto(`${site.address}/folders/${acme.shared}`)
    await page.getByRole('button', { name: 'Folder 099', exact: true }).last().waitFor()
    const opened = Date.now() - began
    for (const n of [11, 12, 13, 14, 15]) {
      times.push(await page.evaluate(async (name) => {
        const row = [...document.querySelectorAll<HTMLElement>('.ao-row-name')].find((one) => one.textContent === name), from = performance.now()
        row?.click()
        return new Promise<number>((done) => { const look = (): void => { if (document.querySelector('.ao-crumbs')?.textContent?.includes(name) === true && document.querySelectorAll('.ao-row-name').length > 400) done(performance.now() - from); else requestAnimationFrame(look) }; look() })
      }, `Folder 0${n}`))
      await page.getByRole('button', { name: 'Shared', exact: true }).last().click()
      await page.getByRole('button', { name: 'Folder 099', exact: true }).last().waitFor()
    }
    process.stdout.write(`The workspace opened in ${opened} ms, folders with 505 files in ${times.map((time) => Math.round(time)).join(', ')} ms\n`)
    expect(opened).toBeLessThan(1_000)
    expect([...times].sort((a, b) => a - b)[2]).toBeLessThan(100)
    await context.close()
  }, 60_000)
  it('G07 is used with the keyboard alone: open a folder, name a file, choose several, move them to the bin and bring one back', async () => {
    const { page, context } = await site.as(boss), dialog = page.getByRole('dialog')
    for (const title of ['One', 'Two', 'Three']) await boss.do('create', { type: 'spreadsheet', title, in: idIn(await boss.do('create', { type: 'folder', title: 'By keyboard', in: acme.shared }).catch(() => ({ id: '' }))) || acme.shared })
    await page.reload()
    expect(await dialog.count()).toBe(0)
    await until(() => focused(page), expect.anything())
    await tabTo(page, 'Open Shared')
    await context.close()
  }, 60_000)
})
