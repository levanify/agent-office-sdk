import type { Letter } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Page } from 'playwright-core'
import { Caller, good } from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const password = 'a long password for tests', trial = { name: 'Trial', files: 100, people: 5, agentWork: 200, requests: null, days: 14 }
const wishes = (page: Page) => ({ email: page.getByLabel('Email address'), name: page.getByLabel('Your name'), password: page.getByLabel(/^Password/), organisation: page.getByLabel('Name of your organisation'), send: page.getByRole('button', { name: 'Send me the link' }) })
async function asksFor(page: Page, address: string, email: string): Promise<void> {
  await page.goto(address)
  await page.getByRole('button', { name: /Start a trial/ }).click()
  const form = wishes(page)
  await form.email.fill(email)
  await form.name.fill('Ana')
  await form.password.fill(password)
  await form.organisation.fill('Acme Foods')
  await form.send.click()
  await page.getByRole('heading', { name: 'Look at your email' }).waitFor()
}

describe('a trial, from the empty page to the first file', () => {
  const letters: Letter[] = []
  let site: Site
  const linkFor = (email: string): string => /https?:\S+#trial=\S+/.exec(letters.findLast((letter) => letter.to.includes(email))?.text ?? '')?.[0] ?? ''
  beforeAll(async () => { site = await Site.open({ plans: { trial, letters: (letter) => { letters.push(letter); return Promise.resolve() } } }) }, 240_000)
  afterAll(async () => { await site.close() })

  it('P01 V06 lets somebody new ask for a trial, open the link from their email on another computer, and write in their first file', async () => {
    const asking = await site.window(), opening = await site.window()
    await asksFor(asking.page, site.address, 'ana@acme.test')
    await opening.page.goto(linkFor('ana@acme.test'))
    await opening.page.getByRole('button', { name: 'Open my office' }).click()
    await opening.page.getByRole('button', { name: 'New', exact: true }).first().click()
    expect(opening.page.url()).not.toContain('trial=')
    await opening.page.getByRole('menuitem', { name: /Spreadsheet/ }).click()
    const name = opening.page.getByRole('dialog').getByRole('textbox')
    await name.fill('Our first budget')
    await name.press('Enter')
    await opening.page.getByRole('grid').waitFor()
    await toCell(opening.page, 'B2')
    await opening.page.keyboard.type('125')
    await opening.page.keyboard.press('Enter')
    await saved(opening.page)
    const [cookie] = await opening.context.cookies(), ana = new Caller(site.office, cookie?.value ?? ''), id = new URL(opening.page.url()).pathname.split('/').at(-1) ?? ''
    await until(() => cellsOf(ana, id, 'Sheet1!B2'), [[125]])
    expect([...asking.problems, ...opening.problems].filter((problem) => !problem.includes('401'))).toEqual([])
    await asking.page.getByRole('button', { name: 'Back' }).click()
    await asking.page.getByLabel('Email address').fill('ana@acme.test')
    await asking.page.getByLabel('Password').fill(password)
    await asking.page.getByRole('button', { name: 'Sign in', exact: true }).click()
    await asking.page.getByRole('button', { name: 'New', exact: true }).first().waitFor()
    await asking.context.close()
    await opening.context.close()
  })
  it('P01 leads back to the beginning from a link that was used already', async () => {
    const { page, context } = await site.window()
    await asksFor(page, site.address, 'twice@acme.test')
    const link = linkFor('twice@acme.test'), second = await site.window()
    await page.goto(link)
    await page.reload()
    await page.getByRole('button', { name: 'Open my office' }).click()
    await page.getByRole('button', { name: 'New', exact: true }).first().waitFor()
    await second.page.goto(link)
    await second.page.getByRole('button', { name: 'Open my office' }).click()
    await second.page.getByText(/used already/).waitFor()
    expect(await second.page.getByRole('heading', { name: 'Your office is ready' }).count()).toBe(0)
    await second.page.getByRole('button', { name: 'Go to the beginning' }).click()
    await second.page.getByRole('button', { name: /Start a trial/ }).waitFor()
    expect(second.page.url()).not.toContain('trial=')
    await second.context.close()
    await context.close()
  })
  it('V02 shows nothing about trials on a server that has none, and to somebody who comes with an invitation', async () => {
    const acme = await site.found(), { key } = good(await site.office.settings.invite(acme.boss.key, 'new@acme.test', false)), invited = await site.window(), plain = await Site.open()
    await invited.page.goto(`${site.address}/#invite=${encodeURIComponent(key)}`)
    await invited.page.getByRole('heading', { name: 'Make your account' }).waitFor()
    expect(await invited.page.getByRole('button', { name: /trial/i }).count()).toBe(0)
    await invited.context.close()
    const { page } = await plain.window()
    await page.goto(plain.address)
    await page.getByRole('heading', { name: 'Sign in' }).waitFor()
    await page.waitForLoadState('networkidle')
    expect(await page.getByRole('button', { name: /trial/i }).count()).toBe(0)
    await plain.close()
  })
})
