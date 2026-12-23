import { scheduler } from 'node:timers/promises'
import type { BrowserContext, Locator, Page } from 'playwright-core'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { given, sheetWith } from '../server/changed-in-office.ts'
import { locked, password } from '../server/locked-files.ts'
import { Caller, good, idIn, joins, type Company } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const account = 'a long password for tests'
const scripts = '**/assets/*.js'
const missing = /There may be a newer version of the page/
const button = (at: Page | Locator, name: string) => at.getByRole('button', { name, exact: true })
const isOnTop = (dialog: Locator) => dialog.evaluate((it) => it.matches(':modal'))

describe('parts of the page that come later', () => {
  let site: Site, acme: Company
  beforeAll(async () => {
    site = await Site.open()
    acme = await site.found()
  }, 240_000)
  afterAll(async () => {
    await site.close()
  })
  const loseScripts = (context: BrowserContext) => context.route(scripts, (route) => route.abort())
  const findScripts = (context: BrowserContext) => context.unroute(scripts)

  it('U08 C07 says that a part did not arrive, keeps what was typed and takes the part at another try [cap:WORK-K1]', async () => {
    const { boss, shared } = acme,
      id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Typed offline', in: shared })),
      { page, context } = await site.as(boss, `/files/${id}`),
      main = page.getByRole('main')
    await page.getByRole('grid').waitFor()
    await toCell(page, 'B2')
    await page.keyboard.type('before')
    await page.keyboard.press('Enter')
    await saved(page)
    await context.setOffline(true)
    await toCell(page, 'B3')
    await page.keyboard.type('while the network was gone')
    await page.keyboard.press('Enter')
    await button(page, 'Settings').click()
    await main.getByText(missing).waitFor()
    await button(main, 'Try again').click()
    await expect.poll(() => button(main, 'Try again').isEnabled()).toBe(true)
    expect(await main.getByText(missing).count()).toBe(1)
    await page.getByRole('navigation', { name: 'Open files' }).getByText('Typed offline').click()
    await page.getByRole('grid').waitFor()
    await context.setOffline(false)
    await saved(page)
    expect(await cellsOf(boss, id, 'Sheet1!B2:B3')).toEqual([['before'], ['while the network was gone']])
    await button(page, 'Settings').click()
    await button(main, 'Try again').click()
    await page.getByRole('heading', { name: 'Settings', exact: true }).waitFor()
    await context.close()
  })
  it('U08 C07 asks to try again in front of the files when the question about sharing did not arrive [cap:WORK-K1]', async () => {
    const { page, context } = await site.as(acme.boss, `/folders/${acme.shared}`)
    await button(page.locator('.ao-files'), 'Share').waitFor()
    await loseScripts(context)
    await button(page.locator('.ao-files'), 'Share').click()
    const lost = page.getByRole('dialog', { name: 'This did not arrive' })
    await lost.getByText(missing).waitFor()
    expect(await isOnTop(lost)).toBe(true)
    await button(lost, 'Cancel').click()
    await lost.waitFor({ state: 'detached' })
    await button(page.locator('.ao-files'), 'Share').click()
    await lost.waitFor()
    await findScripts(context)
    await button(lost, 'Try again').click()
    await page.getByRole('dialog').getByRole('combobox').first().waitFor()
    expect(await lost.count()).toBe(0)
    await context.close()
  })
  it('U08 P01 signs in again while no other part arrives, and saves what was being typed [cap:WORK-K1]', async () => {
    const invited = good(await site.office.settings.invite(acme.boss.key, 'flo@home.test', false)),
      { page, context } = await site.window()
    await page.goto(`${site.address}/#invite=${encodeURIComponent(invited.key)}`)
    await page.getByLabel('Email address').fill('flo@home.test')
    await page.getByLabel('Your name').fill('Flo')
    await page.getByLabel(/^Password/).fill(account)
    await button(page, 'Make the account').click()
    await button(page, 'New').click()
    await page.getByRole('menuitem', { name: /Spreadsheet/ }).click()
    const name = page.getByRole('dialog').getByRole('textbox')
    await name.fill('Typed while signed out')
    await name.press('Enter')
    await page.getByRole('grid').waitFor()
    const id = new URL(page.url()).pathname.split('/').at(-1) ?? '',
      key = (await context.cookies()).at(0)?.value ?? ''
    await loseScripts(context)
    await toCell(page, 'B2')
    await page.keyboard.type('before ')
    for (const session of good(await site.office.settings.sessions(key)))
      await site.office.settings.endSession(key, session.id)
    await page.getByRole('heading', { name: 'Sign in again' }).waitFor()
    await page.getByLabel('Email address').fill('flo@home.test')
    await page.getByLabel(/^Password/).fill(account)
    await button(page, 'Sign in').click()
    await until(() => page.getByRole('heading', { name: 'Sign in again' }).count(), 0)
    await page.keyboard.type('and after')
    await page.keyboard.press('Enter')
    await saved(page)
    const flo = new Caller(site.office, (await context.cookies()).at(0)?.value ?? '')
    expect(await cellsOf(flo, id, 'Sheet1!B2')).toEqual([['before and after']])
    await context.close()
  })
  it('C07 P01 offers another try on the first visit when the workspace itself did not arrive [cap:WORK-K1]', async () => {
    const { page, context } = await site.window(),
      first = new Set(
        [...(await (await fetch(site.address)).text()).matchAll(/\/assets\/[^"]+\.js/g)].map(([path]) => path),
      )
    await context.route(scripts, (route) =>
      first.has(new URL(route.request().url()).pathname) ? route.continue() : route.abort(),
    )
    await page.goto(site.address)
    await page.getByText(missing).waitFor()
    await findScripts(context)
    await button(page, 'Try again').click()
    await page.getByLabel('Email address').waitFor()
    expect(await page.getByText(missing).count()).toBe(0)
    await context.close()
  })
  it('U10 A05 puts every question in front at once on a slow connection, and nothing happens before the answer [cap:WORK-K3]', async () => {
    const { boss, shared } = acme,
      ben = await joins(site.office, acme, 'ben'),
      id = await sheetWith(boss, 'Shared slowly', [[5, 7]], shared),
      buffer = Buffer.from(locked(await given(boss, await sheetWith(boss, 'Prices', [[5, 7, '=A1*B1']], shared)))),
      { page, context } = await site.as(boss, `/folders/${shared}`),
      list = page.locator('.ao-files'),
      asked = page.getByRole('dialog')
    await button(list, 'Shared slowly').waitFor()
    await context.route(scripts, async (route) => {
      await scheduler.wait(3_000)
      await route.continue()
    })
    await button(list, 'Share').click()
    const soon = page.getByRole('dialog', { name: 'One moment' })
    await soon.waitFor({ timeout: 1_500 })
    expect(await isOnTop(soon)).toBe(true)
    await asked.getByRole('combobox').first().waitFor()
    expect(await soon.count()).toBe(0)
    await page.keyboard.press('Escape')
    await asked.waitFor({ state: 'detached' })

    const [chooser] = await Promise.all([
      page.waitForEvent('filechooser'),
      (async () => {
        await button(page, 'New').click()
        await page.getByRole('menuitem', { name: 'Upload files', exact: true }).click()
      })(),
    ])
    await chooser.setFiles({ name: 'Locked.xlsx', mimeType: 'application/octet-stream', buffer })
    const lock = page.getByRole('dialog', { name: 'This file is locked with a password' })
    await lock.waitFor()
    expect(await isOnTop(lock)).toBe(true)
    await lock.getByLabel('Password').fill(password)
    await button(lock, 'Open').click()
    await page.waitForURL(/\/files\/a_/)
    await page.getByRole('grid').waitFor()

    await page.goto(`${site.address}/files/${id}`)
    await page.getByRole('grid').waitFor()
    await context.route('**/v1/approvals/*', async (route) => {
      await scheduler.wait(3_000)
      await route.continue()
    })
    await button(page, 'Share').click()
    await asked.getByRole('combobox').first().fill('ben')
    await button(asked, 'Share').click()
    const approval = page.getByRole('dialog', { name: 'One thing to confirm' })
    await approval.waitFor()
    expect([await isOnTop(approval), await button(approval, 'Yes, go ahead').isDisabled()]).toEqual([true, true])
    expect(await ben.send('fetch', { id, what: 'outline' })).toMatchObject({ refused: 'not_found' })
    await button(page, 'Yes, go ahead').click()
    await until(
      async () => JSON.stringify(await ben.send('fetch', { id, what: 'outline' })).includes('Shared slowly'),
      true,
    )
    await page.goto(`${site.address}/files/${id}`)
    await page.getByRole('grid').waitFor()
    await context.setOffline(true)
    await toCell(page, 'B4')
    await page.keyboard.type('not saved yet')
    await page.keyboard.press('Enter')
    await page.getByRole('button', { name: /^Close Shared slowly/ }).click()
    const unsaved = page.getByRole('dialog', { name: '"Shared slowly" is not saved' })
    await unsaved.waitFor()
    expect(await isOnTop(unsaved)).toBe(true)
    await button(unsaved, 'Keep it open').click()
    await context.setOffline(false)
    await saved(page)
    expect(await cellsOf(boss, id, 'Sheet1!B4')).toEqual([['not saved yet']])
    await context.close()
  }, 240_000)
})
