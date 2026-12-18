import { isRefusal, refuse } from '@office/core'
import { Hono } from 'hono'
import { z } from 'zod'
import { answered, readAs } from './answers.ts'
import { foundOne, intoOrganisation, withInvite, withPassword } from './arriving.ts'
import { addressOf, cookieKey, forgetKey } from './caller.ts'
import type { Doors } from './doors.ts'

const word = z.string().max(300), newAccounts = 20, fromOneApplication = 1_200, Signed = z.strictObject({ message: z.string().max(8_000) })
const Known = z.strictObject({ email: word, password: word }), New = z.strictObject({ key: word, email: word, name: word.min(1), password: word })
const Chosen = z.strictObject({ arrival: word, organisation: word }), Founded = z.strictObject({ arrival: word, name: word })

export function signInRoutes(doors: Doors): Hono {
  const app = new Hono(), { signIn } = doors
  app.post('/sign-in', async (c) => { const asked = await readAs(c, Known); return answered(c, isRefusal(asked) ? asked : await withPassword(c, doors, asked.email, asked.password)) })
  app.post('/sign-in/new', async (c) => {
    const asked = await readAs(c, New)
    if (isRefusal(asked)) return answered(c, asked)
    if (!doors.pace.isWithin(`new ${addressOf(c)}`, newAccounts)) return answered(c, refuse('too_many', 'Too many tries. Wait a minute'))
    const { key, email, name, password } = asked, isInvite = await signIn.invitation(key) !== undefined, made = await signIn.newPassword(key, email, name, password)
    const arriving = isRefusal(made) && isInvite ? await withPassword(c, doors, email, password) : made
    return answered(c, isRefusal(arriving) ? made : isInvite ? await withInvite(doors, arriving, key) : arriving)
  })
  app.post('/sign-in/organisation', async (c) => { const asked = await readAs(c, Chosen); return answered(c, isRefusal(asked) ? asked : await intoOrganisation(c, doors, asked.arrival, asked.organisation)) })
  app.post('/sign-in/found', async (c) => { const asked = await readAs(c, Founded); return answered(c, isRefusal(asked) ? asked : await foundOne(c, doors, asked.arrival, asked.name)) })
  app.get('/v1/sign-in', (c) => c.json({ with: doors.openIds.map(({ provider: { name, title } }) => ({ name, title, address: `${doors.origin}/sign-in/with/${name}` })) }))
  app.post('/v1/sign-in', async (c) => {
    const asked = await readAs(c, Signed)
    if (isRefusal(asked)) return answered(c, asked)
    if (!doors.pace.isWithin(`signed ${addressOf(c)}`, fromOneApplication)) return answered(c, refuse('too_many', 'Too many people at once. Wait a minute'))
    const started = await doors.ownApplications.enter(asked.message)
    return answered(c, isRefusal(started) ? started : { token: started.key, endsAt: started.endsAt.toISOString() })
  })
  app.post('/sign-out', async (c) => {
    const key = cookieKey(c, doors)
    if (key !== undefined) await doors.settings.signOut(key)
    forgetKey(c, doors)
    return answered(c, true)
  })
  return app
}
