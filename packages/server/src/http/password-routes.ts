import { type Page, type Ask, post, idIn, get } from './route.ts'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, readAs, refuse, type Refusal } from '@office/core'
import { Effect, Result, Schema } from 'effect'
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

export function passwordRoutes(doors: Doors): readonly Page[] {
  const { desk } = doors
  const mayTry = (ask: Ask, id: string) => (): Refusal | undefined =>
    doors.pace.isWithin('passwordsForOneFile', id) &&
    doors.pace.isWithin('passwordsFromOneAddress', addressOf(ask, doors))
      ? undefined
      : refuse('too_many', 'Too many tries. Wait a minute')
  const sentPassword = (ask: Ask): Effect.Effect<string | Refusal, Trouble> =>
    Effect.gen(function* () {
      const body = yield* bodyAs(ask, Schema.Union([Body, Schema.Unknown]))
      if (isRefusal(body)) return body
      return Result.getOrUndefined(readAs(Body, body))?.password ?? unusable()
    })
  const opens = (
    ask: Ask,
    key: string,
    id: string,
    password: string | Refusal,
  ): Effect.Effect<true | Refusal, Trouble> =>
    Effect.gen(function* () {
      return isRefusal(password) ? password : yield* openUpload(desk, key, id, password, mayTry(ask, id))
    })
  const gives = (ask: Ask, id: string, key: string, password: string | Refusal) =>
    Effect.gen(function* () {
      return isRefusal(password) ? password : yield* giveLocked(desk, id, key, password, mayTry(ask, id))
    })

  const uploadPage = (ask: Ask, id: string, no?: Refusal): Effect.Effect<Response, Trouble> =>
    Effect.gen(function* () {
      const at = `/uploads/${encodeURIComponent(id)}/password`,
        key = cookieKey(ask, doors),
        name = key === undefined ? undefined : yield* nameOfUpload(desk, key, id)
      if (name === undefined || (isRefusal(name) && ['no_session', 'closed'].includes(name.refused)))
        return toSignIn(at)
      if (isRefusal(name)) return page('There is no such file', html`${problem(name)}`, { status: 404 })
      return page(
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
    })

  const copyPage = (id: string, key: string, no?: Refusal): Response =>
    page(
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
  return [
    post('/v1/uploads/:id/password', (ask) =>
      Effect.gen(function* () {
        const key = keyOf(ask, doors)
        return isRefusal(key) ? refused(key) : answered(yield* opens(ask, key, idIn(ask), yield* sentPassword(ask)))
      }),
    ),
    post('/v1/downloads/:id/password', (ask) =>
      Effect.gen(function* () {
        const file = yield* gives(ask, idIn(ask), ask.query['key'] ?? '', yield* sentPassword(ask))
        return isRefusal(file) ? refused(file) : attached(file)
      }),
    ),
    get('/uploads/:id/password', (ask) => uploadPage(ask, idIn(ask))),
    post('/uploads/:id/password', (ask) =>
      Effect.gen(function* () {
        const id = idIn(ask),
          key = cookieKey(ask, doors)
        if (key === undefined) return yield* uploadPage(ask, id)
        const done = yield* opens(ask, key, id, usable((yield* formOf(ask)).get('password')))
        return isRefusal(done)
          ? yield* uploadPage(ask, id, done)
          : page('The file is open', html`<p>Go back to where you sent it, and go on there.</p>`)
      }),
    ),
    get('/downloads/:id/password', (ask) => Effect.succeed(copyPage(idIn(ask), ask.query['key'] ?? ''))),
    post('/downloads/:id/password', (ask) =>
      Effect.gen(function* () {
        const id = idIn(ask),
          form = yield* formOf(ask),
          key = form.get('key') ?? ask.query['key'] ?? '',
          password = form.get('password'),
          file =
            password === form.get('again')
              ? yield* gives(ask, id, key, usable(password))
              : refuse('invalid', 'The two passwords are not the same')
        return isRefusal(file) ? copyPage(id, key, file) : attached(file)
      }),
    ),
  ]
}
