import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { idIn, holderOf, type Caller } from '../server/test-office.ts'
import { builtPage } from './built-pages.ts'
import { Site } from './site.ts'

const guest = `
import {ArtifactCard,OfficeProvider,OfficeWorkspace} from '@office/react'

const signIn=async()=>(await fetch('/office-token',{method:'POST'})).text()
const id=new URLSearchParams(location.search).get('file')
export function OurApp({server}){
  return <OfficeProvider server={server} signIn={signIn}><ArtifactCard id={id} kind="spreadsheet" title="Budget" /><OfficeWorkspace /></OfficeProvider>
}
`

const Me = Schema.Struct({ person: Schema.Struct({ name: Schema.String }) })

const appFolder = await builtPage('app', guest)

it('U08 a page that names its own person never works as somebody else who is signed in to the server [cap:WORK-K2]', async () => {
  const site = await Site.open({ appFolder })
  try {
    const company = await site.found(),
      { boss } = company,
      token = await site.hostApp.personIn(
        site.address,
        { id: company.id, name: 'acme' },
        { id: 'user-7', name: 'nia' },
      ),
      nia = holderOf(site.office, token)
    const id = idIn(await nia.do('create', { type: 'spreadsheet', title: 'Budget' }))
    await nia.edit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[120]] }])
    const nameOf = async (who: Caller) =>
      Schema.decodeUnknownSync(Me)((await site.visitor(who).send('GET', '/v1/me')).json).person.name
    expect(await nameOf(nia)).not.toBe(await nameOf(boss))
    expect(await boss.send('fetch', { id, what: 'content' })).toMatchObject({ refused: 'not_found' })

    const { page, context } = await site.as(boss, '/robots.txt')
    const signedIn = await context.cookies(site.address),
      people: string[] = []
    let asked = 0
    await context.route('**/office-token', async (route) => {
      asked += 1
      await route.fulfill({ body: token })
    })
    page.on('response', (response) => {
      if (new URL(response.url()).pathname !== '/v1/me' || !response.ok()) return
      void response.json().then((me: unknown) => people.push(Schema.decodeUnknownSync(Me)(me).person.name))
    })
    await page.goto(`${site.address}/?file=${id}`)
    await expect.poll(() => [...new Set(people)], { timeout: 45_000 }).toEqual([await nameOf(nia)])
    await page
      .getByRole('button', { name: /Budget/ })
      .first()
      .click()
    await page.getByRole('grid').waitFor()
    await page.getByText('120', { exact: true }).first().waitFor({ state: 'attached' })
    expect(asked).toBe(1)
    expect(new Set(people)).toEqual(new Set([await nameOf(nia)]))
    expect(signedIn).not.toEqual([])
    expect(await context.cookies(site.address)).toEqual(signedIn)
  } finally {
    await site.close()
  }
}, 240000)
