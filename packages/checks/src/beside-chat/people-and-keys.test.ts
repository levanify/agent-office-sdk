import { generateKeyPairSync, sign } from 'node:crypto'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { BrowserContext, Locator, Page } from 'playwright-core'
import {
  agentOf,
  comesIn,
  company,
  everybodyIn,
  good,
  idIn,
  joins,
  leaves,
  peopleOf,
  personIn,
  tokenOf,
  type Caller,
  type Company,
} from '../server/test-office.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const day = 86_400_000
const ours = generateKeyPairSync('ed25519'),
  coded = (value: unknown): string => Buffer.from(JSON.stringify(value)).toString('base64url')
function licenceFor(days: number): { readonly file: string; readonly publicKey: string } {
  const lastDay = new Date(Date.now() + days * day).toISOString().slice(0, 10),
    text = `${coded({ alg: 'EdDSA', typ: 'office-licence' })}.${coded({ id: 'l1', customer: 'Acme', issued: new Date().toISOString(), lastDay })}`
  return {
    file: `${text}.${sign(null, Buffer.from(text), ours.privateKey).toString('base64url')}`,
    publicKey: ours.publicKey.export({ type: 'spki', format: 'pem' }).toString(),
  }
}
const part = (page: Page, title: string) =>
  page.locator('.ao-part').filter({ has: page.getByRole('heading', { name: title }) })

describe('people, teams and keys in our own app', () => {
  let site: Site, acme: Company, boss: Caller, ben: Caller
  beforeAll(async () => {
    site = await Site.open({ licence: licenceFor(12) })
    acme = await site.found()
    boss = acme.boss
    ben = await joins(site.office, acme, 'ben')
  }, 240_000)
  afterAll(async () => {
    await site.close()
  })
  const signsIn = async (context: BrowserContext, name: string): Promise<void> => {
    await context.addCookies(comesIn(site.office, personIn(acme, name), acme.id).cookies(site.address).slice(0, 1))
  }
  const sharing = async (page: Page): Promise<Locator> => {
    await page.getByRole('button', { name: 'Share', exact: true }).click()
    await page.getByRole('button', { name: 'Add or change people' }).click()
    return page.locator('agent-share').getByRole('dialog')
  }

  it('P01 leads a person to sign in and back to the file they came for', async () => {
    const id = await boss.do('create', { type: 'spreadsheet', title: 'Came for this', in: acme.shared }).then(idIn),
      { page, context } = await site.window()
    await page.goto(`${site.address}/files/${id}`)
    expect(await page.getByRole('link', { name: 'Sign in', exact: true }).getAttribute('href')).toBe(
      `${site.address}/access/signin?${new URLSearchParams({ return: `/files/${id}` }).toString()}`,
    )
    await signsIn(context, 'boss')
    await page.reload()
    await page.getByRole('grid').waitFor()
    await page.getByRole('button', { name: 'boss, your account' }).click()
    await page.getByRole('menuitem', { name: 'Sign out' }).click()
    await page.getByRole('heading', { name: 'Sign in', exact: true }).waitFor()
    await page.reload()
    await page.getByRole('heading', { name: 'Sign in', exact: true }).waitFor()
    await context.close()
  })
  it('O04 lets a person with several organisations choose where to work, and opens a file of another one where it is', async () => {
    const other = await company(site.office, 'other'),
      id = idIn(await other.boss.do('create', { type: 'spreadsheet', title: 'In the other one', in: other.shared }))
    peopleOf(site.office).join(personIn(acme, 'ben'), other.id)
    good(
      await other.boss.approve(
        await other.boss.send('share', {
          id: other.shared,
          change: { kind: 'give', to: everybodyIn(other), role: 'viewer' },
          changeId: other.boss.changeId(),
        }),
      ),
    )
    const { page, context } = await site.as(ben)
    await page.getByRole('button', { name: 'Work somewhere else' }).click()
    await page.getByRole('menuitem', { name: 'Only me' }).click()
    await until(() => page.locator('.ao-organisation').innerText(), 'Only me')
    expect(await page.getByRole('button', { name: 'Share', exact: true }).count()).toBe(0)
    await page.goto(`${site.address}/files/${id}`)
    await page.getByRole('grid').waitFor()
    expect(await page.locator('.ao-organisation').innerText()).toBe('other')
    peopleOf(site.office).leave(personIn(acme, 'ben'), other.id)
    await page.reload()
    await page.getByRole('heading', { name: 'Where do you want to work?' }).waitFor()
    await page.getByRole('button', { name: 'acme', exact: true }).click()
    await until(() => page.locator('.ao-organisation').innerText(), 'acme')
    await context.close()
  })
  it('P03 shares a file with a group in the window of Agent Access, and everybody in the group sees it', async () => {
    peopleOf(site.office).group('Deal team', acme.id, personIn(acme, 'ben'))
    const id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'For the deal team' })),
      { page, context } = await site.as(boss, `/files/${id}`),
      his = await site.as(ben, '/shared')
    await his.page.getByText('Nothing here yet').waitFor()
    const window = await sharing(page)
    await window.getByRole('combobox', { name: 'Add people' }).fill('Deal')
    await window.getByRole('option', { name: /Deal team/ }).click()
    await window.getByRole('combobox', { name: 'What Deal team can do' }).waitFor()
    await window.getByRole('button', { name: 'Close' }).click()
    await page.locator('.ao-people').getByText('Deal team', { exact: true }).waitFor()
    await page.getByText(/Only you can open your My files$/).waitFor()
    await his.page.getByText('For the deal team').waitFor()
    expect(await cellsOf(ben, id, 'Sheet1!A1')).toEqual([[null]])
    await context.close()
    await his.context.close()
  })
  it('P03 never shares with the wrong one of two people who have the same name', async () => {
    const first = await joins(site.office, acme, 'Sam Lee'),
      second = await joins(site.office, acme, 'Sam Lee'),
      id = idIn(await boss.do('create', { type: 'spreadsheet', title: 'For one Sam' })),
      { page, context } = await site.as(boss, `/files/${id}`),
      window = await sharing(page)
    await window.getByRole('combobox', { name: 'Add people' }).fill('Sam')
    await until(() => window.getByRole('option', { name: /Sam Lee/ }).count(), 2)
    await window
      .getByRole('option', { name: /Sam Lee/ })
      .last()
      .click()
    await until(
      async () => JSON.stringify(await second.send('fetch', { id, what: 'outline' })).includes('For one Sam'),
      true,
    )
    expect(await first.send('fetch', { id, what: 'outline' })).toMatchObject({ refused: 'not_found' })
    await context.close()
  })
  it('P07 gives the address for an agent, and stops an agent at once that the person disconnects', async () => {
    const agent = await agentOf(boss),
      { page, context } = await site.as(boss, '/settings')
    await part(page, 'Agents and apps').getByText(`${site.address}/mcp`).waitFor()
    expect(await agent.send('search', {})).toHaveProperty('results')
    peopleOf(site.office).disallow(tokenOf(agent))
    expect(await agent.send('search', {})).toMatchObject({ refused: 'no_session' })
    expect(await boss.send('search', {})).toHaveProperty('results')
    await context.close()
  })
  it('O03 gives the files of somebody who left an owner', async () => {
    const dan = await joins(site.office, acme, 'dan', 'editor'),
      id = await dan.do('create', { type: 'spreadsheet', title: 'What Dan made' })
    await leaves(site.office, acme, 'dan')
    const { page, context } = await site.as(boss, '/settings')
    await page.getByRole('button', { name: 'Give What Dan made to somebody' }).click()
    await page.getByRole('menuitem', { name: 'ben' }).click()
    await until(() => page.getByText('What Dan made').count(), 0)
    expect(JSON.stringify(await ben.do('fetch', { id: idIn(id), what: 'outline' }))).toContain('What Dan made')
    await context.close()
  })
  it('V03 tells an administrator that the licence ends soon, and nobody else', async () => {
    const one = await site.as(boss),
      two = await site.as(ben)
    await one.page
      .getByText(/licence/i)
      .first()
      .waitFor()
    await two.page.getByText('Nothing in here yet').waitFor()
    expect(await two.page.getByText(/licence/i).count()).toBe(0)
    await one.context.close()
    await two.context.close()
  })
  it('U08 keeps what a person types when their session ends, and saves it after they sign in again', async () => {
    await joins(site.office, acme, 'flo')
    const { page, context } = await site.window()
    await signsIn(context, 'flo')
    await page.goto(site.address)
    await page.getByRole('button', { name: 'New', exact: true }).click()
    await page.getByRole('menuitem', { name: /Spreadsheet/ }).click()
    const name = page.getByRole('dialog').getByRole('textbox')
    await name.fill('Typed while signed out')
    await name.press('Enter')
    await page.getByRole('grid').waitFor()
    const id = new URL(page.url()).pathname.split('/').at(-1) ?? ''
    await toCell(page, 'B2')
    await page.keyboard.type('before ')
    await site.endsSession(context)
    await page.getByRole('heading', { name: 'Sign in again' }).waitFor()
    await signsIn(context, 'flo')
    await page.evaluate(() => {
      globalThis.dispatchEvent(new Event('focus'))
    })
    await until(() => page.getByRole('heading', { name: 'Sign in again' }).count(), 0)
    await page.keyboard.type('and after')
    await page.keyboard.press('Enter')
    await saved(page)
    expect(await cellsOf(comesIn(site.office, personIn(acme, 'flo'), acme.id), id, 'Sheet1!B2')).toEqual([
      ['before and after'],
    ])
    await context.close()
  })
})
