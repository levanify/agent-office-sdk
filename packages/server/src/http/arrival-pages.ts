import { isRefusal, type Refusal } from '@office/core'
import { Hono, type Context } from 'hono'
import { deleteCookie, getCookie, setCookie } from 'hono/cookie'
import type { Arriving } from '../access/sign-in.ts'
import { formOf } from './answers.ts'
import { broughtBack, closedHere, foundOne, intoOrganisation, withInvite, withPassword, type ClosedHere } from './arriving.ts'
import type { Doors } from './doors.ts'
import { hidden, html, page, type Html } from './pages.ts'

const going = 'office-going'
export const nextFrom = (asked: string | undefined): string => (asked !== undefined && /^\/(?![/\\])[^\s\\]*$/.test(asked) ? asked : '/')
const problem = (no: Refusal | undefined): Html | undefined => (no === undefined ? undefined : html`<p class="bad" role="alert">${no.message}</p>`)

export function signInPage(c: Context, doors: Doors, next: string, no?: Refusal, why?: string): Response {
  const others = doors.openIds.map(({ provider }) => html`<a class="press" href="${`/sign-in/with/${provider.name}?${new URLSearchParams({ next }).toString()}`}">${provider.title}</a>`)
  return page(c, 'Sign in to Agent Office', html`${why === undefined ? undefined : html`<p class="soft">${why}</p>`}${problem(no)}${others}<form method="post" action="/arrive">${hidden({ next })}
    <label>Email address<input name="email" type="email" autocomplete="username" required></label><label>Password<input name="password" type="password" autocomplete="current-password" required></label><button class="main">Sign in</button></form>`, { status: no === undefined ? 200 : 403 })
}
const closedOne = (arrival: string, next: string, { id, name, says, mayBringBack }: ClosedHere): Html =>
  html`<p class="soft">${says}.</p>${mayBringBack ? html`<form method="post" action="/arrive/back">${hidden({ arrival, next, organisation: id })}<button>Bring ${name} back</button></form>` : undefined}`
function choosePage(c: Context, { arrival, organisations }: Arriving, next: string, closed: readonly ClosedHere[], no?: Refusal): Response {
  const body = organisations.length === 0
    ? html`<p class="soft">Files, people and sharing belong to an organisation. You will be its administrator.</p><form method="post" action="/arrive/found">${hidden({ arrival, next })}<label>Name of the organisation<input name="name" maxlength="100" required></label><button class="main">Continue</button></form>`
    : html`<form method="post" action="/arrive/organisation">${hidden({ arrival, next })}${organisations.map((o) => html`<button name="organisation" value="${o.id}">${o.name}</button>`)}</form>`
  return page(c, organisations.length === 0 ? 'Name your organisation' : 'Where do you want to work?', html`${problem(no)}${closed.map((one) => closedOne(arrival, next, one))}${body}`, { status: no === undefined ? 200 : 400 })
}
async function goOn(c: Context, doors: Doors, arriving: Arriving, next: string): Promise<Response> {
  const [only, another] = arriving.organisations, closed = await closedHere(doors, arriving.arrival)
  if (only === undefined || another !== undefined || closed.length > 0) return choosePage(c, arriving, next, closed)
  const no = await intoOrganisation(c, doors, arriving.arrival, only.id)
  return isRefusal(no) ? signInPage(c, doors, next, no) : c.redirect(next, 303)
}

export function arrivalPages(doors: Doors): Hono {
  const app = new Hono(), secure = doors.origin.startsWith('https:')
  app.get('/sign-in', (c) => signInPage(c, doors, nextFrom(c.req.query('next'))))
  app.post('/arrive', async (c) => {
    const form = await formOf(c), next = nextFrom(form.get('next')), arriving = await withPassword(c, doors, form.get('email') ?? '', form.get('password') ?? '')
    return isRefusal(arriving) ? signInPage(c, doors, next, arriving) : goOn(c, doors, arriving, next)
  })
  app.post('/arrive/organisation', async (c) => {
    const form = await formOf(c), next = nextFrom(form.get('next')), no = await intoOrganisation(c, doors, form.get('arrival') ?? '', form.get('organisation') ?? '')
    return isRefusal(no) ? signInPage(c, doors, next, no) : c.redirect(next, 303)
  })
  app.post('/arrive/found', async (c) => {
    const form = await formOf(c), next = nextFrom(form.get('next')), arrival = form.get('arrival') ?? '', no = await foundOne(c, doors, arrival, form.get('name') ?? '')
    return isRefusal(no) ? no.refused === 'invalid' ? choosePage(c, { arrival, organisations: [] }, next, [], no) : signInPage(c, doors, next, no) : c.redirect(next, 303)
  })
  app.post('/arrive/back', async (c) => {
    const form = await formOf(c), next = nextFrom(form.get('next')), no = await broughtBack(c, doors, form.get('arrival') ?? '', form.get('organisation') ?? '')
    return isRefusal(no) ? signInPage(c, doors, next, no) : c.redirect(next, 303)
  })
  app.get('/sign-in/with/:name', async (c) => {
    const openId = doors.openIds.find((o) => o.provider.name === c.req.param('name'))
    if (openId === undefined) return page(c, 'There is nothing here', html`<p>This way of signing in is not set up.</p>`, { status: 404 })
    const next = nextFrom(c.req.query('next')), begun = await openId.begin(next, c.req.query('invite'))
    if (isRefusal(begun)) return signInPage(c, doors, next, begun)
    const { url, state } = begun
    setCookie(c, going, state, { httpOnly: true, secure, sameSite: 'Lax', path: '/sign-in/back', maxAge: 600 })
    return c.redirect(url, 302)
  })
  app.get('/sign-in/back/:name', async (c) => {
    const openId = doors.openIds.find((o) => o.provider.name === c.req.param('name')), state = c.req.query('state') ?? '', code = c.req.query('code') ?? '', mine = getCookie(c, going)
    deleteCookie(c, going, { path: '/sign-in/back', secure })
    if (openId === undefined || state === '' || code === '' || mine !== state) return signInPage(c, doors, '/', undefined, 'This sign-in did not finish. Begin again.')
    const back = await openId.finish(state, code)
    if (isRefusal(back)) return signInPage(c, doors, '/', back)
    const arrived = await doors.signIn.arrive(back.who), arriving = back.invite === undefined ? arrived : await withInvite(doors, arrived, back.invite)
    return isRefusal(arriving) ? signInPage(c, doors, back.next, arriving) : goOn(c, doors, arriving, back.next)
  })
  return app
}
