import { isRefusal, readAs, refuse, type Refusal } from '@office/core'
import { Hono, type Context } from 'hono'
import { Result, Schema } from 'effect'
import { giveLocked, nameOfUpload, openUpload } from '../actions/locked-files.ts'
import { answered, bodyAs, formOf, refused, statusOf } from './answers.ts'
import { attached } from './attached.ts'
import { addressOf, cookieKey, keyOf, toSignIn } from './caller.ts'
import type { Doors } from './doors.ts'
import { hidden, html, page, type Html } from './pages.ts'

const Password = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255))
const Body = Schema.Struct({ password: Password })
const unusable = (): Refusal => refuse('invalid', 'A password has 1 to 255 characters')
const usable = (password: string | undefined): string | Refusal =>
  Result.getOrUndefined(readAs(Password, password)) ?? unusable()
const problem = (no: Refusal | undefined): Html | undefined =>
  no === undefined ? undefined : html`<p class="bad" role="alert">${no.message}</p>`
const statusOfPage = (no: Refusal | undefined): 200 | 400 | 403 | 404 | 429 => {
  if (no === undefined) return 200
  const status = statusOf(no.refused)
  return status === 403 || status === 404 || status === 429 ? status : 400
}

export function passwordRoutes(doors: Doors): Hono {
  const app = new Hono(),
    { desk } = doors
  const mayTry = (c: Context, id: string) => (): Refusal | undefined =>
    doors.pace.isWithin('passwordsForOneFile', id) &&
    doors.pace.isWithin('passwordsFromOneAddress', addressOf(c, doors))
      ? undefined
      : refuse('too_many', 'Too many tries. Wait a minute')
  const sentPassword = async (c: Context): Promise<string | Refusal> => {
    const body = await bodyAs(c, Schema.Union([Body, Schema.Unknown]))
    if (isRefusal(body)) return body
    return Result.getOrUndefined(readAs(Body, body))?.password ?? unusable()
  }
  const opens = async (c: Context, key: string, id: string, password: string | Refusal): Promise<true | Refusal> =>
    isRefusal(password) ? password : openUpload(desk, key, id, password, mayTry(c, id))
  const gives = async (c: Context, id: string, key: string, password: string | Refusal) =>
    isRefusal(password) ? password : giveLocked(desk, id, key, password, mayTry(c, id))

  app.post('/v1/uploads/:id/password', async (c) => {
    const key = keyOf(c, doors)
    return isRefusal(key) ? refused(c, key) : answered(c, await opens(c, key, c.req.param('id'), await sentPassword(c)))
  })
  app.post('/v1/downloads/:id/password', async (c) => {
    const file = await gives(c, c.req.param('id'), c.req.query('key') ?? '', await sentPassword(c))
    return isRefusal(file) ? refused(c, file) : attached(c, file)
  })

  const uploadPage = async (c: Context, id: string, no?: Refusal): Promise<Response> => {
    const at = `/uploads/${encodeURIComponent(id)}/password`,
      key = cookieKey(c, doors),
      name = key === undefined ? undefined : await nameOfUpload(desk, key, id)
    if (name === undefined || (isRefusal(name) && ['no_session', 'closed'].includes(name.refused)))
      return toSignIn(c, at)
    if (isRefusal(name)) return page(c, 'There is no such file', html`${problem(name)}`, { status: 404 })
    return page(
      c,
      'This file is locked with a password',
      html`${problem(no)}
        <p>${name}</p>
        <p class="soft">
          The password is used once, to open this file. We do not keep it, and an agent never sees it. Copies that you
          download later are not locked unless you ask for that.
        </p>
        <form method="post" action="${at}">
          <label>Password<input name="password" type="password" maxlength="255" autocomplete="off" required /></label
          ><button class="main">Open the file</button>
        </form>`,
      { status: statusOfPage(no) },
    )
  }
  app.get('/uploads/:id/password', (c) => uploadPage(c, c.req.param('id')))
  app.post('/uploads/:id/password', async (c) => {
    const id = c.req.param('id'),
      key = cookieKey(c, doors)
    if (key === undefined) return uploadPage(c, id)
    const done = await opens(c, key, id, usable((await formOf(c)).get('password')))
    return isRefusal(done)
      ? uploadPage(c, id, done)
      : page(c, 'The file is open', html`<p>Go back to where you sent it, and go on there.</p>`)
  })

  const copyPage = (c: Context, id: string, key: string, no?: Refusal): Response =>
    page(
      c,
      'Lock this copy with a password',
      html`${problem(no)}
        <p class="soft">
          Office asks for this password whenever somebody opens the copy. We do not keep it, so nobody can find it again
          for you.
        </p>
        <form method="post" action="${`/downloads/${encodeURIComponent(id)}/password`}">
          ${hidden({ key })}<label
            >Password<input
              name="password"
              type="password"
              maxlength="255"
              autocomplete="new-password"
              required /></label
          ><label
            >The same password again<input
              name="again"
              type="password"
              maxlength="255"
              autocomplete="new-password"
              required /></label
          ><button class="main">Download the locked copy</button>
        </form>`,
      { status: statusOfPage(no) },
    )
  app.get('/downloads/:id/password', (c) => copyPage(c, c.req.param('id'), c.req.query('key') ?? ''))
  app.post('/downloads/:id/password', async (c) => {
    const id = c.req.param('id'),
      form = await formOf(c),
      key = form.get('key') ?? c.req.query('key') ?? '',
      password = form.get('password'),
      file =
        password === form.get('again')
          ? await gives(c, id, key, usable(password))
          : refuse('invalid', 'The two passwords are not the same')
    return isRefusal(file) ? copyPage(c, id, key, file) : attached(c, file)
  })
  return app
}
