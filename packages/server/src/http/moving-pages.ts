import { type Page, type Ask, get, post } from './route.ts'
import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, type Refusal } from '@office/core'
import { inWords } from '../access/day-in-words.ts'
import { formOf } from './answers.ts'
import { cookieKey, toSignIn } from './caller.ts'
import type { Doors } from './doors.ts'
import { html, page } from './pages.ts'

const at = '/organisation/move'
const aboutFiles =
  'Files that only some people can open come along too, each locked for itself. But whoever runs the new server can reach everything that is on it. A file that should not go has to be in the bin before then: such a file stays behind and is deleted here with the rest'
export const movesText = (
  name: string,
  administrator: boolean,
  { from, by }: { readonly from: Date; readonly by: string },
): string =>
  `${by} has asked to move ${name} to another server, from ${inWords(from)} on. ${aboutFiles}. ${administrator ? 'You can take this back in the settings' : 'An administrator can take this back in the settings'}`

export function movingPages(doors: Doors): readonly Page[] {
  const { settings } = doors
  const bad = (no: Refusal | undefined) =>
    no === undefined ? undefined : html`<p class="bad" role="alert">${no.message}</p>`
  const shows = (
    ask: Ask,
    run: (key: string) => Effect.Effect<Refusal | undefined, Trouble>,
  ): Effect.Effect<Response, Trouble> =>
    Effect.gen(function* () {
      const key = cookieKey(ask, doors),
        me = key === undefined ? undefined : yield* settings.me(key)
      if (key === undefined || me === undefined || isRefusal(me)) return toSignIn(at)
      const { name, id } = me.organisation
      if (!me.administrator)
        return page('Only an administrator can do this', html`<p>Ask an administrator of ${name}.</p>`, {
          status: 403,
        })
      const no = yield* run(key),
        its = yield* settings.movesFrom(key),
        status = no === undefined ? 200 : 403
      if (isRefusal(its)) return toSignIn(at)
      if (its.from !== undefined)
        return page(
          `${name} will move`,
          html`${bad(no)}
            <p>
              From ${inWords(its.from)} on, the person who looks after this server can make the copy. Give them this ID:
              <b>${id}</b>
            </p>
            <p>
              Everybody sees a note about it until then. While the copy is made nobody can open ${name}. It opens again
              on the new server.
            </p>
            <form method="post" action="${at}/cancel"><button>Do not move</button></form>
            <p><a href="/">Back to the files</a></p>`,
          { status },
        )
      return page(
        `Move ${name} to another server`,
        html`${bad(no)}
          <p>
            Everything goes along: files with their history, folders, and who may open them. The new server has to know
            the same people: connect it to the same Agent Access.
          </p>
          <p>${aboutFiles}. If there are such files, their owners have 7 days before the copy can be made.</p>
          <form method="post" action="${at}">
            <label
              >The code of the new server<textarea name="code" rows="6" autocomplete="off" required></textarea></label
            ><button>Ask for the move</button>
          </form>
          <p><a href="/">Back to the files</a></p>`,
        { status },
      )
    })
  return [
    get(at, (ask) => shows(ask, () => Effect.undefined)),
    post(at, (ask) =>
      shows(ask, (key) =>
        Effect.gen(function* () {
          const done = yield* settings.askToMove(key, (yield* formOf(ask)).get('code') ?? '', doors.now())
          return isRefusal(done) ? done : undefined
        }),
      ),
    ),
    post(`${at}/cancel`, (ask) =>
      shows(ask, (key) =>
        Effect.gen(function* () {
          const done = yield* settings.cancelMove(key)
          return isRefusal(done) ? done : undefined
        }),
      ),
    ),
  ]
}
