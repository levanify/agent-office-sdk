import { isRefusal, type Refusal } from '@office/core'
import { Hono, type Context } from 'hono'
import { inWords } from '../access/day-in-words.ts'
import { formOf } from './answers.ts'
import { cookieKey } from './caller.ts'
import type { Doors } from './doors.ts'
import { html, page } from './pages.ts'

const at = '/organisation/delete'
export function closingPages(doors: Doors): Hono {
  const app = new Hono(), { settings } = doors
  const ask = (c: Context, name: string, no?: Refusal): Response => page(c, `Delete ${name}`, html`<p>Nobody can open ${name} from that moment on. For 30 days an administrator can bring everything back on the page for signing in. Then all files, people and settings are deleted for good.</p>${no === undefined ? undefined : html`<p class="bad" role="alert">${no.message}</p>`}
    <form method="post" action="${at}"><label>Type the name of the organisation<input name="name" autocomplete="off" required></label><button>Delete ${name}</button></form><p><a href="/">Back to the files</a></p>`, { status: no === undefined ? 200 : 403 })
  const toSignIn = (c: Context): Response => c.redirect(`/sign-in?${new URLSearchParams({ next: at }).toString()}`, 303)
  app.get(at, async (c) => {
    const key = cookieKey(c, doors), me = key === undefined ? undefined : await settings.me(key)
    if (me === undefined || isRefusal(me)) return toSignIn(c)
    return me.administrator ? ask(c, me.organisation.name) : page(c, 'Only an administrator can do this', html`<p>Ask an administrator of ${me.organisation.name}.</p>`, { status: 403 })
  })
  app.post(at, async (c) => {
    const key = cookieKey(c, doors), me = key === undefined ? undefined : await settings.me(key)
    if (key === undefined || me === undefined || isRefusal(me)) return toSignIn(c)
    const { name } = me.organisation, done = await settings.deleteOrganisation(key, (await formOf(c)).get('name') ?? '', doors.now())
    return isRefusal(done) ? ask(c, name, done) : page(c, `${name} is closed`, html`<p>Until ${inWords(done.until)} an administrator can bring it back on the <a href="/sign-in">page for signing in</a>. Then it is deleted for good.</p>`)
  })
  return app
}
