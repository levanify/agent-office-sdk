import { type Page, get, post } from './route.ts'
import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, type Refusal } from '@office/core'
import { inWords } from '../access/day-in-words.ts'
import { formOf, goesTo } from './answers.ts'
import { cookieKey, toSignIn } from './caller.ts'
import type { Doors } from './doors.ts'
import { html, page } from './pages.ts'

const at = '/organisation/delete',
  back = '/organisation/back'
export function closingPages(doors: Doors): readonly Page[] {
  const { settings } = doors
  const form = (name: string, no?: Refusal): Response =>
    page(
      `Delete ${name}`,
      html`<p>
          Nobody can open ${name} from that moment on. For 30 days an administrator can bring everything back on this
          server. Then all files and settings are deleted for good.
        </p>
        ${no === undefined ? undefined : html`<p class="bad" role="alert">${no.message}</p>`}
        <form method="post" action="${at}">
          <label>Type the name of the organisation<input name="name" autocomplete="off" required /></label
          ><button>Delete ${name}</button>
        </form>
        <p><a href="/">Back to the files</a></p>`,
      { status: no === undefined ? 200 : 403 },
    )
  const closed = (key: string, no?: Refusal): Effect.Effect<Response, Trouble> =>
    Effect.gen(function* () {
      const its = yield* settings.closed(key)
      if (isRefusal(its)) return its.refused === 'no_session' ? toSignIn(back) : goesTo('/')
      return page(
        `${its.name} is closed`,
        html`${no === undefined ? undefined : html`<p class="bad" role="alert">${no.message}</p>`}
          <p>${its.says}.</p>
          ${its.mayBringBack ? html`<form method="post" action="${back}"><button class="main">Bring ${its.name} back</button></form>` : undefined}`,
        { status: no === undefined ? 200 : 403 },
      )
    })
  return [
    get(at, (ask) =>
      Effect.gen(function* () {
        const key = cookieKey(ask, doors),
          me = key === undefined ? undefined : yield* settings.me(key)
        if (me === undefined || isRefusal(me)) return toSignIn(at)
        return me.administrator
          ? form(me.organisation.name)
          : page('Only an administrator can do this', html`<p>Ask an administrator of ${me.organisation.name}.</p>`, {
              status: 403,
            })
      }),
    ),
    post(at, (ask) =>
      Effect.gen(function* () {
        const key = cookieKey(ask, doors),
          me = key === undefined ? undefined : yield* settings.me(key)
        if (key === undefined || me === undefined || isRefusal(me)) return toSignIn(at)
        const { name } = me.organisation,
          done = yield* settings.deleteOrganisation(key, (yield* formOf(ask)).get('name') ?? '', doors.now())
        return isRefusal(done)
          ? form(name, done)
          : page(
              `${name} is closed`,
              html`<p>
                Until ${inWords(done.until)} an administrator can <a href="${back}">bring it back</a>. Then it is
                deleted for good.
              </p>`,
            )
      }),
    ),
    get(back, (ask) => {
      const key = cookieKey(ask, doors)
      return key === undefined ? Effect.succeed(toSignIn(back)) : closed(key)
    }),
    post(back, (ask) =>
      Effect.gen(function* () {
        const key = cookieKey(ask, doors),
          done = key === undefined ? undefined : yield* settings.bringBack(key, doors.now())
        return key === undefined ? toSignIn(back) : isRefusal(done) ? yield* closed(key, done) : goesTo('/')
      }),
    ),
  ]
}
